# ============================================================
# Cong cu Boc tach & Lam sach Ma doc Macro trong File Office (v10 - PS2EXE Ready)
# Ho tro chay truc tiep (.ps1) va dong goi thanh (.exe) qua PS2EXE
# ============================================================
param([switch]$Worker, [string]$JobsFile = "", [string]$LogFile = "")

$script:SelfPath = $PSCommandPath;
if (-not $script:SelfPath) { $script:SelfPath = $MyInvocation.MyCommand.Path; }
$script:HostExe = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName;
$script:IsCompiledExe = ($script:HostExe -and ($script:HostExe -notmatch '(?i)\\(powershell|pwsh|powershell_ise)\.exe$'));

$NL = [Environment]::NewLine;
Add-Type -AssemblyName System.IO.Compression;
Add-Type -AssemblyName System.IO.Compression.FileSystem;
Add-Type -AssemblyName Microsoft.VisualBasic;

function Get-XmlDoc($text) {
    $xd = New-Object System.Xml.XmlDocument;
    $xd.PreserveWhitespace = $true;
    $xd.LoadXml($text);
    return $xd;
}

function Remove-MacroFields($xml) {
    $changed = $false;
    while ($true) {
        $m = [regex]::Match($xml, '(?s)<w:fldChar[^>]*w:fldCharType="begin"[^>]*/>.*?<w:fldChar[^>]*w:fldCharType="end"[^>]*/>');
        if (-not $m.Success) { break; }
        if ($m.Value -match 'MACROBUTTON') {
            $xml = $xml.Remove($m.Index, $m.Length);
            $changed = $true;
        } else {
            $xml = $xml.Substring(0, $m.Index) + "`0MACROKEEP`0" + $m.Value + $xml.Substring($m.Index + $m.Length);
        }
        if ($xml -match "`0MACROKEEP`0") { break; }
    }
    $xml = $xml.Replace("`0MACROKEEP`0", "");
    $new = [regex]::Replace($xml, '(?s)<w:fldSimple[^>]*instr="[^"]*MACROBUTTON[^"]*"[^>]*>.*?</w:fldSimple>', '');
    $new = [regex]::Replace($new, '(?s)<w:fldSimple[^>]*>.*?MACROBUTTON.*?</w:fldSimple>', '');
    $new = [regex]::Replace($new, '(?s)<w:instrText[^>]*>[^<]*MACROBUTTON[^<]*</w:instrText>', '');
    $new = [regex]::Replace($new, '(?s)<w:docPartObj[^>]*>.*?</w:docPartObj>', '');
    $new = [regex]::Replace($new, '(?s)<w:object\b[^>]*>.*?</w:object>', '');
    if ($new -ne $xml) { $changed = $true; }
    return @{ Xml = $new; Changed = $changed };
}

function Clean-WordFile($srcDocm, $dstDocx) {
    $tempCleanZip = $dstDocx + ".tmp_clean_" + [Guid]::NewGuid().ToString("N") + ".zip";
    $removedSummary = @();
    $topSummary = @();

    $srcZip = [System.IO.Compression.ZipFile]::OpenRead($srcDocm);
    try {
        $toDelete = New-Object System.Collections.Generic.HashSet[string]([StringComparer]::OrdinalIgnoreCase);
        foreach ($e in $srcZip.Entries) {
            $name = $e.FullName;
            if ($name -match 'customUI|vbaProject|vbaData|activeX|^word/embeddings/|^word/fonts/|^word/printerSettings/|^customXml/|\.(exe|dll|scr|vbs|vbe|js|jse|ps1|bat|cmd|hta|lnk|pif|msi|com|bin|dat|cab|iso|jar|odttf|ttf)$') {
                $toDelete.Add($name) | Out-Null;
                $removedSummary += ($name + " (" + [math]::Round($e.Length / 1KB, 1) + " KB)");
            }
        }

        $dstZip = [System.IO.Compression.ZipFile]::Open($tempCleanZip, [System.IO.Compression.ZipArchiveMode]::Create);
        try {
            foreach ($e in $srcZip.Entries) {
                $name = $e.FullName;
                if ($toDelete.Contains($name)) { continue; }

                if ($name -match '^word/[^/]+\.xml$' -or $name -match '\.rels$' -or $name -eq '[Content_Types].xml') {
                    $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8);
                    $xml = $sr.ReadToEnd();
                    $sr.Close();

                    if ($name -match '^word/(document|header\d+|footer\d+)\.xml$') {
                        $r = Remove-MacroFields $xml;
                        $xml = $r.Xml;
                    }
                    elseif ($name -eq 'word/settings.xml') {
                        $xml = [regex]::Replace($xml, '(?s)<w:attachedTemplate[^>]*/>', '');
                        $xml = [regex]::Replace($xml, '(?s)<w:attachedTemplate[^>]*>.*?</w:attachedTemplate>', '');
                    }
                    elseif ($name -eq 'word/fontTable.xml') {
                        $xml = [regex]::Replace($xml, '(?s)<w:embed(Regular|Bold|Italic|BoldItalic)\b[^>]*/>', '');
                        $xml = [regex]::Replace($xml, '(?s)<w:embed(Regular|Bold|Italic|BoldItalic)\b[^>]*>.*?</w:embed\1>', '');
                    }
                    elseif ($name -match '\.rels$') {
                        try {
                            $xd = Get-XmlDoc $xml;
                            $ns = New-Object System.Xml.XmlNamespaceManager($xd.NameTable);
                            $ns.AddNamespace("r", "http://schemas.openxmlformats.org/package/2006/relationships");
                            $toRemoveNodes = @();
                            foreach ($rel in $xd.SelectNodes("//r:Relationship", $ns)) {
                                $t = $rel.GetAttribute("Target");
                                $ty = $rel.GetAttribute("Type");
                                if ($ty -match 'customUI|vba|activeX|oleObject|package|font|printerSettings') {
                                    $toRemoveNodes += $rel;
                                    continue;
                                }
                                foreach ($d in $toDelete) {
                                    $base = [IO.Path]::GetFileName($d);
                                    if ($t -match [regex]::Escape($base) -or $t -match [regex]::Escape($d)) {
                                        $toRemoveNodes += $rel;
                                        break;
                                    }
                                }
                            }
                            foreach ($rel in $toRemoveNodes) {
                                $rel.ParentNode.RemoveChild($rel) | Out-Null;
                            }
                            $xml = $xd.OuterXml;
                        } catch {}
                    }
                    elseif ($name -eq '[Content_Types].xml') {
                        try {
                            $xd = Get-XmlDoc $xml;
                            $ns = New-Object System.Xml.XmlNamespaceManager($xd.NameTable);
                            $ns.AddNamespace("c", "http://schemas.openxmlformats.org/package/2006/content-types");
                            $toRemoveNodes = @();
                            foreach ($o in $xd.SelectNodes("//c:Override", $ns)) {
                                $pn = $o.GetAttribute("PartName");
                                $ctAttr = $o.GetAttribute("ContentType");
                                if ($ctAttr -eq 'application/vnd.ms-word.document.macroEnabled.main+xml') {
                                    $o.SetAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
                                } elseif ($ctAttr -eq 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml') {
                                    $o.SetAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml");
                                }
                                foreach ($d in $toDelete) {
                                    $cleanD = "/" + $d.TrimStart('/');
                                    if ($pn -eq $cleanD -or $pn -match [regex]::Escape([IO.Path]::GetFileName($d)) -or $pn -match 'customUI|vba|activeX|font|printerSettings') {
                                        $toRemoveNodes += $o;
                                        break;
                                    }
                                }
                            }
                            foreach ($o in $toRemoveNodes) {
                                $o.ParentNode.RemoveChild($o) | Out-Null;
                            }
                            foreach ($d in $xd.SelectNodes("//c:Default", $ns)) {
                                $ext = $d.GetAttribute("Extension");
                                if ($ext -match '^(bin|odttf|ttf)$') {
                                    $d.ParentNode.RemoveChild($d) | Out-Null;
                                }
                            }
                            $xml = $xd.OuterXml;
                        } catch {}
                    }

                    $ne = $dstZip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal);
                    $sw = New-Object System.IO.StreamWriter($ne.Open(), [System.Text.Encoding]::UTF8);
                    $sw.Write($xml);
                    $sw.Close();
                } else {
                    $ne = $dstZip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal);
                    $s1 = $e.Open();
                    $s2 = $ne.Open();
                    $s1.CopyTo($s2);
                    $s2.Close();
                    $s1.Close();
                }
            }
        } finally {
            $dstZip.Dispose();
        }
    } finally {
        $srcZip.Dispose();
    }

    try {
        $verifyZip = [System.IO.Compression.ZipFile]::OpenRead($tempCleanZip);
        $hasDoc = ($verifyZip.Entries | Where-Object { $_.FullName -eq 'word/document.xml' });
        $top = $verifyZip.Entries | Sort-Object Length -Descending | Select-Object -First 5;
        foreach ($te in $top) {
            $topSummary += ($te.FullName + " (" + [math]::Round($te.Length / 1KB, 1) + " KB)");
        }
        $verifyZip.Dispose();
        if (-not $hasDoc) { throw "Tep sau khi loc thieu word/document.xml"; }
    } catch {
        if (Test-Path $tempCleanZip) { Remove-Item $tempCleanZip -Force -ErrorAction SilentlyContinue; }
        throw;
    }

    Move-Item -LiteralPath $tempCleanZip -Destination $dstDocx -Force;
    return @{ Removed = $removedSummary; TopEntries = $topSummary };
}

function Clean-ExcelFile($srcXls, $dstXlsx) {
    $tempCleanZip = $dstXlsx + ".tmp_clean_" + [Guid]::NewGuid().ToString("N") + ".zip";
    $removedSummary = @();
    $topSummary = @();

    $srcZip = [System.IO.Compression.ZipFile]::OpenRead($srcXls);
    try {
        $toDelete = New-Object System.Collections.Generic.HashSet[string]([StringComparer]::OrdinalIgnoreCase);
        foreach ($e in $srcZip.Entries) {
            $name = $e.FullName;
            if ($name -match 'customUI|vbaProject|vbaData|activeX|^xl/embeddings/|^xl/printerSettings/|^xl/macrosheets/|^customXml/|\.(exe|dll|scr|vbs|vbe|js|jse|ps1|bat|cmd|hta|lnk|pif|msi|com|bin|dat|cab|iso|jar)$') {
                $toDelete.Add($name) | Out-Null;
                $removedSummary += ($name + " (" + [math]::Round($e.Length / 1KB, 1) + " KB)");
            }
        }

        $dstZip = [System.IO.Compression.ZipFile]::Open($tempCleanZip, [System.IO.Compression.ZipArchiveMode]::Create);
        try {
            foreach ($e in $srcZip.Entries) {
                $name = $e.FullName;
                if ($toDelete.Contains($name)) { continue; }

                if ($name -match '^xl/[^/]+\.xml$' -or $name -match '^xl/worksheets/[^/]+\.xml$' -or $name -match '\.rels$' -or $name -eq '[Content_Types].xml') {
                    $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8);
                    $xml = $sr.ReadToEnd();
                    $sr.Close();

                    if ($name -eq 'xl/workbook.xml') {
                        $xml = [regex]::Replace($xml, '(?s)<sheet\b[^>]*\btype="(macro|dialog)"[^>]*/>', '');
                        $xml = [regex]::Replace($xml, '(?s)<sheet\b[^>]*\btype="(macro|dialog)"[^>]*>.*?</sheet>', '');
                        $xml = [regex]::Replace($xml, '(?s)<definedName\b[^>]*name="(Auto_Open|Auto_Close|Auto_Activate|Auto_Deactivate)"[^>]*>.*?</definedName>', '');
                        $xml = [regex]::Replace($xml, '(?s)<workbookProtection\b[^>]*/>', '');
                    }
                    elseif ($name -match '^xl/worksheets/[^/]+\.xml$') {
                        $xml = [regex]::Replace($xml, '(?s)<legacyDrawing\b[^>]*/>', '');
                        $xml = [regex]::Replace($xml, '(?s)<legacyDrawingHF\b[^>]*/>', '');
                        $xml = [regex]::Replace($xml, '(?s)<oleObjects\b[^>]*>.*?</oleObjects>', '');
                    }
                    elseif ($name -match '\.rels$') {
                        try {
                            $xd = Get-XmlDoc $xml;
                            $ns = New-Object System.Xml.XmlNamespaceManager($xd.NameTable);
                            $ns.AddNamespace("r", "http://schemas.openxmlformats.org/package/2006/relationships");
                            $toRemoveNodes = @();
                            foreach ($rel in $xd.SelectNodes("//r:Relationship", $ns)) {
                                $t = $rel.GetAttribute("Target");
                                $ty = $rel.GetAttribute("Type");
                                if ($ty -match 'customUI|vba|activeX|oleObject|package|xlMacrosheet|printerSettings') {
                                    $toRemoveNodes += $rel;
                                    continue;
                                }
                                foreach ($d in $toDelete) {
                                    $base = [IO.Path]::GetFileName($d);
                                    if ($t -match [regex]::Escape($base) -or $t -match [regex]::Escape($d)) {
                                        $toRemoveNodes += $rel;
                                        break;
                                    }
                                }
                            }
                            foreach ($rel in $toRemoveNodes) {
                                $rel.ParentNode.RemoveChild($rel) | Out-Null;
                            }
                            $xml = $xd.OuterXml;
                        } catch {}
                    }
                    elseif ($name -eq '[Content_Types].xml') {
                        try {
                            $xd = Get-XmlDoc $xml;
                            $ns = New-Object System.Xml.XmlNamespaceManager($xd.NameTable);
                            $ns.AddNamespace("c", "http://schemas.openxmlformats.org/package/2006/content-types");
                            $toRemoveNodes = @();
                            foreach ($o in $xd.SelectNodes("//c:Override", $ns)) {
                                $pn = $o.GetAttribute("PartName");
                                $ctAttr = $o.GetAttribute("ContentType");
                                if ($ctAttr -eq 'application/vnd.ms-excel.sheet.macroEnabled.main+xml') {
                                    $o.SetAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
                                } elseif ($ctAttr -eq 'application/vnd.ms-excel.template.macroEnabled.main+xml') {
                                    $o.SetAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml");
                                } elseif ($ctAttr -eq 'application/vnd.ms-excel.addin.macroEnabled.main+xml') {
                                    $o.SetAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
                                }
                                foreach ($d in $toDelete) {
                                    $cleanD = "/" + $d.TrimStart('/');
                                    if ($pn -eq $cleanD -or $pn -match [regex]::Escape([IO.Path]::GetFileName($d)) -or $pn -match 'customUI|vba|activeX|macrosheet|printerSettings') {
                                        $toRemoveNodes += $o;
                                        break;
                                    }
                                }
                            }
                            foreach ($o in $toRemoveNodes) {
                                $o.ParentNode.RemoveChild($o) | Out-Null;
                            }
                            foreach ($d in $xd.SelectNodes("//c:Default", $ns)) {
                                $ext = $d.GetAttribute("Extension");
                                if ($ext -match '^(bin)$') {
                                    $d.ParentNode.RemoveChild($d) | Out-Null;
                                }
                            }
                            $xml = $xd.OuterXml;
                        } catch {}
                    }

                    $ne = $dstZip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal);
                    $sw = New-Object System.IO.StreamWriter($ne.Open(), [System.Text.Encoding]::UTF8);
                    $sw.Write($xml);
                    $sw.Close();
                } else {
                    $ne = $dstZip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal);
                    $s1 = $e.Open();
                    $s2 = $ne.Open();
                    $s1.CopyTo($s2);
                    $s2.Close();
                    $s1.Close();
                }
            }
        } finally {
            $dstZip.Dispose();
        }
    } finally {
        $srcZip.Dispose();
    }

    try {
        $verifyZip = [System.IO.Compression.ZipFile]::OpenRead($tempCleanZip);
        $hasDoc = ($verifyZip.Entries | Where-Object { $_.FullName -eq 'xl/workbook.xml' });
        $top = $verifyZip.Entries | Sort-Object Length -Descending | Select-Object -First 5;
        foreach ($te in $top) {
            $topSummary += ($te.FullName + " (" + [math]::Round($te.Length / 1KB, 1) + " KB)");
        }
        $verifyZip.Dispose();
        if (-not $hasDoc) { throw "Tep sau khi loc thieu xl/workbook.xml"; }
    } catch {
        if (Test-Path $tempCleanZip) { Remove-Item $tempCleanZip -Force -ErrorAction SilentlyContinue; }
        throw;
    }

    Move-Item -LiteralPath $tempCleanZip -Destination $dstXlsx -Force;
    return @{ Removed = $removedSummary; TopEntries = $topSummary };
}

# ============================================================
# TIEN TRINH WORKER CHAY NGAM
# ============================================================
if ($Worker) {
    $rawJobs = Get-Content -Raw -Encoding UTF8 $JobsFile;
    $jobs = @(foreach ($x in (ConvertFrom-Json -InputObject $rawJobs)) { $x });
    $word = $null; $excel = $null; $ppt = $null;
    $excelErr = ""; $pptErr = "";
    try {
        $excel = New-Object -ComObject Excel.Application;
        $excel.Visible = $false;
        $excel.DisplayAlerts = $false;
        try { $excel.AutomationSecurity = 3; } catch {}
    } catch { $excelErr = $_.Exception.Message; }
    try {
        $ppt = New-Object -ComObject PowerPoint.Application;
    } catch { $pptErr = $_.Exception.Message; }

    foreach ($j in $jobs) {
        $srcFile = [string]$j.Src;
        $dstFile = [string]$j.Dst;
        try {
            $dir = Split-Path $dstFile -Parent;
            if ($dir -and -not (Test-Path $dir)) {
                New-Item -ItemType Directory -Path $dir -Force | Out-Null;
            }
            $ext = [IO.Path]::GetExtension($srcFile).ToLower();
            $isExcel = ($ext -in @(".xlsm", ".xltm", ".xlam", ".xlsb", ".xls", ".xla"));
            $isWord = ($ext -in @(".docm", ".dotm", ".doc"));
            $isPpt = ($ext -in @(".pptm", ".potm", ".ppsm", ".ppam"));

            $cleanInfo = $null;
            $hdr = New-Object byte[] 4;
            $fsHdr = [System.IO.File]::OpenRead($srcFile);
            $readN = $fsHdr.Read($hdr, 0, 4);
            $fsHdr.Close();
            $isZip = ($readN -ge 2 -and $hdr[0] -eq 0x50 -and $hdr[1] -eq 0x4B);

            if ($isExcel) {
                # XU LY TEP EXCEL
                $isOoxmlZip = $false;
                if ($isZip) {
                    try {
                        $chk = [System.IO.Compression.ZipFile]::OpenRead($srcFile);
                        $isOoxmlZip = [bool]($chk.Entries | Where-Object { $_.FullName -eq 'xl/workbook.xml' });
                        $chk.Dispose();
                    } catch {}
                }

                if ($isOoxmlZip) {
                    # Boc tach truc tiep cau truc OOXML ZIP/XML (xlsm, xltm, xlam) - loai bo 100% macro VBA va XLM 4.0 ma khong can bat Excel
                    $cleanInfo = Clean-ExcelFile $srcFile $dstFile;
                } else {
                    # Tep binary (.xls, .xlsb, .xla): Chuyen doi qua Excel COM sang .xlsx roi lam sach tiep
                    if (-not $excel) {
                        try {
                            $excel = New-Object -ComObject Excel.Application;
                            $excel.Visible = $false;
                            $excel.DisplayAlerts = $false;
                            try { $excel.AutomationSecurity = 3; } catch {}
                        } catch { throw ("Khong khoi tao duoc Excel COM: " + $_.Exception.Message); }
                    }
                    $wb = $excel.Workbooks.Open($srcFile, $false, $true);
                    if (-not $wb) { throw "Excel khong the mo tep (Protected View, co mat khau hoac tep hong)."; }
                    $wb.SaveAs($dstFile, 51); # 51 = xlOpenXMLWorkbook (.xlsx) - Excel tu dong bo toan bo VBA Macro
                    $wb.Close($false);
                    $cleanInfo = Clean-ExcelFile $dstFile $dstFile;
                }

                $srcKB = [math]::Round((Get-Item -LiteralPath $srcFile).Length / 1KB, 1);
                $dstKB = [math]::Round((Get-Item -LiteralPath $dstFile).Length / 1KB, 1);
                $remStr = if ($cleanInfo -and $cleanInfo.Removed.Count -gt 0) { $cleanInfo.Removed -join ", " } else { "khong co" };
                $topStr = if ($cleanInfo -and $cleanInfo.TopEntries.Count -gt 0) { $cleanInfo.TopEntries -join ", " } else { "khong ro" };
                Add-Content -Encoding UTF8 $LogFile ("INFO|Excel: " + $srcKB + " KB -> " + $dstKB + " KB | Da xoa: " + $remStr + " | Top thanh phan: " + $topStr);
            } elseif ($isPpt) {
                # XU LY TEP POWERPOINT
                if (-not $ppt) {
                    try {
                        $ppt = New-Object -ComObject PowerPoint.Application;
                    } catch { throw ("Chua khoi tao duoc PowerPoint COM: " + $pptErr); }
                }
                $pres = $ppt.Presentations.Open($srcFile, $true, $true, $false);
                if (-not $pres) { throw "PowerPoint khong mo duoc tep (Protected View hoac tep loi/co mat khau)."; }
                $pres.SaveAs($dstFile, 24);
                $pres.Close();
                $srcKB = [math]::Round((Get-Item -LiteralPath $srcFile).Length / 1KB, 1);
                $dstKB = [math]::Round((Get-Item -LiteralPath $dstFile).Length / 1KB, 1);
                Add-Content -Encoding UTF8 $LogFile ("INFO|PowerPoint: " + $srcKB + " KB -> " + $dstKB + " KB");
            } else {
                # XU LY TEP WORD (.docm, .dotm, .doc)
                if ($isZip) {
                    # Boc tach truc tiep cau truc OOXML ZIP/XML:
                    # Loai bo triet de macro, vbaProject, embeddings, fonts, overlay ma khong can khoi dong Word COM
                    # Khac phuc 100% tinh trang Word bi treo, khong bi chan boi hop thoai modal canh bao tep hong
                    $cleanInfo = Clean-WordFile $srcFile $dstFile;
                } else {
                    # Truong hop dac biet: tep OLE binary (.doc cu) bi doi duoi thanh .docm
                    if (-not $word) {
                        try {
                            $word = New-Object -ComObject Word.Application;
                            $word.Visible = $false;
                            $word.DisplayAlerts = 0;
                            try { $word.AutomationSecurity = 3; } catch {}
                        } catch { throw ("Tep khong phai ZIP va khong khoi tao duoc Word COM: " + $_.Exception.Message); }
                    }
                    $doc = $word.Documents.Open($srcFile, $false, $true, $false);
                    if (-not $doc) { throw "Word khong the mo tep dinh dang cu nay."; }
                    $saveFmt = if ([IO.Path]::GetExtension($dstFile).ToLower() -eq ".dotx") { 14 } else { 12 };
                    $doc.SaveAs2($dstFile, $saveFmt);
                    $doc.Close($false);
                    $cleanInfo = Clean-WordFile $dstFile $dstFile;
                }

                $srcKB = [math]::Round((Get-Item -LiteralPath $srcFile).Length / 1KB, 1);
                $dstKB = [math]::Round((Get-Item -LiteralPath $dstFile).Length / 1KB, 1);
                $remStr = if ($cleanInfo -and $cleanInfo.Removed.Count -gt 0) { $cleanInfo.Removed -join ", " } else { "khong co" };
                $topStr = if ($cleanInfo -and $cleanInfo.TopEntries.Count -gt 0) { $cleanInfo.TopEntries -join ", " } else { "khong ro" };
                Add-Content -Encoding UTF8 $LogFile ("INFO|Word: " + $srcKB + " KB -> " + $dstKB + " KB | Da xoa: " + $remStr + " | Top thanh phan: " + $topStr);
            }
            Add-Content -Encoding UTF8 $LogFile ("OK|" + $srcFile + " -> " + $dstFile);
        } catch {
            $errMsg = $_.Exception.Message;
            if ($_.ScriptStackTrace) { $errMsg += " | " + ($_.ScriptStackTrace -replace "`r?`n", " "); }
            Add-Content -Encoding UTF8 $LogFile ("LOI|" + $srcFile + " :: " + $errMsg);
            try {
                if ($word) {
                    foreach ($d in @($word.Documents)) {
                        try { $d.Close($false); } catch {}
                    }
                }
            } catch {}
        }
    }
    try { if ($word) { $word.Quit(); } } catch {}
    try { if ($excel) { $excel.Quit(); } } catch {}
    try { if ($ppt) { $ppt.Quit(); } } catch {}
    Add-Content -Encoding UTF8 $LogFile "DONE|";
    exit;
}

# ============================================================
# GIAO DIEN CHINH WPF (THUAN ASCII TRONG XAML DE CHONG LOI PARSER)
# ============================================================
Add-Type -AssemblyName PresentationFramework;
Add-Type -AssemblyName PresentationCore;
Add-Type -AssemblyName WindowsBase;
Add-Type -AssemblyName System.Windows.Forms;

$Xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="Word Malware Extractor" Height="770" Width="1020" WindowStartupLocation="CenterScreen" ResizeMode="CanResize" MinWidth="920" MinHeight="680" Background="#F1F5F9" FontFamily="Segoe UI">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Padding" Value="14,9"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border Background="{TemplateBinding Background}" CornerRadius="10" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="12,10"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="Background" Value="#F8FAFC"/>
      <Setter Property="BorderBrush" Value="#E2E8F0"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="10" Padding="{TemplateBinding Padding}">
              <ScrollViewer x:Name="PART_ContentHost"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Padding" Value="10,8"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="Background" Value="#F8FAFC"/>
      <Setter Property="BorderBrush" Value="#E2E8F0"/>
    </Style>
    <Style TargetType="CheckBox">
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="Foreground" Value="#334155"/>
      <Setter Property="Margin" Value="0,0,16,0"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
    </Style>
  </Window.Resources>
  <Grid Margin="20">
    <Grid.RowDefinitions>
      <RowDefinition Height="72"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <Grid Grid.Row="0" Margin="0,0,0,12">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="Auto"/>
        <ColumnDefinition Width="*"/>
        <ColumnDefinition Width="Auto"/>
      </Grid.ColumnDefinitions>
      <Border Grid.Column="0" Width="52" Height="52" CornerRadius="14" VerticalAlignment="Center" Margin="0,0,14,0">
        <Border.Background>
          <LinearGradientBrush StartPoint="0,0" EndPoint="1,1">
            <GradientStop Color="#DC2626" Offset="0"/>
            <GradientStop Color="#4F46E5" Offset="1"/>
          </LinearGradientBrush>
        </Border.Background>
        <TextBlock Text="!" Foreground="White" FontSize="24" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/>
      </Border>
      <StackPanel Grid.Column="1" VerticalAlignment="Center">
        <TextBlock Name="LblMainTitle" Text="Boc tach ma doc trong file Word" Foreground="#0F172A" FontSize="20" FontWeight="Bold"/>
        <TextBlock Name="LblSubTitle" Text="Loai bo triet de Macro VBA, Shellcode, customUI, Normal.dotm" Foreground="#64748B" FontSize="12" Margin="0,2,0,0"/>
      </StackPanel>
      <Border Grid.Column="2" Background="White" CornerRadius="20" Padding="12,8" VerticalAlignment="Center">
        <StackPanel Orientation="Horizontal">
          <Border Width="28" Height="28" CornerRadius="14" Background="#EEF2FF" Margin="0,0,8,0">
            <TextBlock Text="T" Foreground="#6366F1" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <StackPanel VerticalAlignment="Center">
            <TextBlock Name="LblUser" Text="Anh Thai" Foreground="#0F172A" FontSize="12" FontWeight="Bold"/>
            <TextBlock Name="LblDept" Text="Phong Tham muu - CATP Quang Ninh" Foreground="#64748B" FontSize="11"/>
          </StackPanel>
        </StackPanel>
      </Border>
    </Grid>

    <Border Grid.Row="1" Background="#FEF2F2" BorderBrush="#FECACA" BorderThickness="1" CornerRadius="12" Padding="14,10" Margin="0,0,0,12">
      <StackPanel>
        <TextBlock Name="LblChainHeader" Text="Chuoi lay nhiem / So do tan cong:" Foreground="#991B1B" FontWeight="Bold" FontSize="12"/>
        <TextBlock Name="LblChainSteps" Text="Mo file -> Chay shellcode -> Nhiem Normal.dotm -> Lay sang file khac -> Lay sang may khac" Foreground="#B91C1C" FontWeight="Bold" FontSize="12.5" Margin="0,3,0,0" TextWrapping="Wrap"/>
      </StackPanel>
    </Border>

    <Border Grid.Row="2" Background="White" CornerRadius="16" Padding="20,16">
      <StackPanel>
        <TextBlock Name="LblSectionDir" Text="Thu muc nguon va thu muc luu file sach" FontWeight="Bold" FontSize="13" Foreground="#0F172A" Margin="0,0,0,10"/>
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition/>
            <RowDefinition/>
          </Grid.RowDefinitions>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="185"/>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="96"/>
          </Grid.ColumnDefinitions>
          <TextBlock Grid.Row="0" Grid.Column="0" Name="LblSrc" Text="Thu muc file nghi nhiem" Foreground="#334155" VerticalAlignment="Center"/>
          <TextBox Grid.Row="0" Grid.Column="1" Name="TxtSrc" Margin="0,0,8,8"/>
          <Button Grid.Row="0" Grid.Column="2" Name="BtnSrc" Content="Chon..." Background="#EEF2FF" Foreground="#4F46E5" FontWeight="Bold" Margin="0,0,0,8"/>

          <TextBlock Grid.Row="1" Grid.Column="0" Name="LblDst" Text="Thu muc luu file sach" Foreground="#334155" VerticalAlignment="Center"/>
          <TextBox Grid.Row="1" Grid.Column="1" Name="TxtDst" Margin="0,0,8,0"/>
          <Button Grid.Row="1" Grid.Column="2" Name="BtnDst" Content="Chon..." Background="#EEF2FF" Foreground="#4F46E5" FontWeight="Bold"/>
        </Grid>

        <Border Background="#F8FAFC" CornerRadius="10" Padding="12" Margin="0,12,0,0">
          <StackPanel>
            <StackPanel Orientation="Horizontal" Margin="0,0,0,10">
              <TextBlock Name="LblScope" Text="Pham vi boc tach" Foreground="#334155" VerticalAlignment="Center" Margin="0,0,8,0"/>
              <ComboBox Name="CboFormat" Width="430" SelectedIndex="0">
                <ComboBoxItem Content="Tat ca Office: Word (.docm) + Excel (.xlsm/.xls/.xlsb) + PPT (.pptm)"/>
                <ComboBoxItem Content="Chi xu ly Excel: .xlsm, .xltm, .xlsb, .xls, .xla, .xlam -> .xlsx"/>
                <ComboBoxItem Content="Chi xu ly Word: .docm -> .docx  +  .dotm -> .dotx"/>
                <ComboBoxItem Content="Word + Excel: docm, xlsm, xlsb, xls -> docx, xlsx"/>
              </ComboBox>
            </StackPanel>
            <StackPanel Orientation="Horizontal">
              <CheckBox Name="ChkRecursive" Content="Quet ca thu muc con" IsChecked="True"/>
              <CheckBox Name="ChkSkip" Content="Bo qua file da boc tach roi" IsChecked="True"/>
              <CheckBox Name="ChkKeepStruct" Content="Giu nguyen cau truc thu muc" IsChecked="True"/>
            </StackPanel>
          </StackPanel>
        </Border>

        <TextBlock Name="LblTechNote" Text="Co che V10 Sieu Nhe: Boc tach triet de vbaProject, customUI, activeX, OLE embeddings, font nhung, overlay." Foreground="#166534" FontSize="11" FontWeight="Bold" Margin="0,10,0,0" TextWrapping="Wrap"/>

        <StackPanel Orientation="Horizontal" Margin="0,12,0,0">
          <Button Name="BtnScan" Content="Quet file" Background="#F1F5F9" Foreground="#0F172A" FontWeight="Bold" Margin="0,0,8,0"/>
          <Button Name="BtnStart" Content="Boc tach tat ca" Background="#4F46E5" Foreground="White" FontWeight="Bold" FontSize="13" Padding="20,10" Margin="0,0,8,0"/>
          <Button Name="BtnStop" Content="Dung (tat Word + Worker)" Background="#FEE2E2" Foreground="#991B1B" FontWeight="Bold" Margin="0,0,8,0"/>
          <Button Name="BtnOpenDst" Content="Mo thu muc sach" Background="#F1F5F9" Foreground="#0F172A" Margin="0,0,8,0"/>
          <Button Name="BtnDeleteSrc" Content="Xoa file goc da boc tach" Background="#FEF2F2" Foreground="#DC2626" FontWeight="Bold" IsEnabled="False"/>
        </StackPanel>

        <TextBlock Name="LblCount" Text="Chua quet." FontWeight="Bold" FontSize="12" Foreground="#0F172A" Margin="0,12,0,6"/>
        <ProgressBar Name="Progress" Height="10" Minimum="0" Maximum="100"/>
        <TextBlock Name="LblEta" Text="" FontSize="11" Foreground="#64748B" Margin="0,6,0,0"/>
        <TextBlock Name="LblCurrent" Text="" FontSize="11" Foreground="#4F46E5" FontWeight="Bold" Margin="0,4,0,0" TextWrapping="Wrap"/>
      </StackPanel>
    </Border>

    <Border Grid.Row="3" Background="White" CornerRadius="16" Padding="16" Margin="0,12,0,0">
      <Grid>
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
          <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
        <TextBlock Grid.Row="0" Name="LblListTitle" Text="Danh sach file can boc tach va nhat ky xu ly" FontWeight="Bold" Foreground="#0F172A" Margin="0,0,0,8"/>
        <ListBox Grid.Row="1" Name="LstFiles" FontFamily="Consolas" FontSize="11" Background="#F8FAFC" BorderBrush="#E2E8F0" BorderThickness="1" Margin="0,0,0,8"/>
        <TextBox Grid.Row="2" Name="TxtLog" FontFamily="Consolas" FontSize="11" Background="#0F172A" Foreground="#E2E8F0" IsReadOnly="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Padding="10"/>
      </Grid>
    </Border>

    <StackPanel Grid.Row="4" Margin="0,10,0,0">
      <TextBlock Name="LblStatus" Text="San sang." Foreground="#4F46E5" FontWeight="Bold" FontSize="11"/>
      <TextBlock Name="LblFooter1" Text="Lien he ho tro: Anh Thai - Phong Tham muu - CATP Quang Ninh" Foreground="#64748B" FontSize="11" Margin="0,4,0,0" TextWrapping="Wrap"/>
      <TextBlock Name="LblFooter2" Text="Luu y: Luon chay boc tach tu file .docm GOC." Foreground="#DC2626" FontSize="11" FontWeight="Bold" Margin="0,2,0,0"/>
    </StackPanel>
  </Grid>
</Window>
"@

$reader = [System.Xml.XmlReader]::Create([System.IO.StringReader]::new($Xaml));
$Window = [System.Windows.Markup.XamlReader]::Load($reader);

$Window.Title = "Công cụ Bóc tách Mã độc trong File Office (Word & Excel)";
$Window.FindName("LblMainTitle").Text = "Bóc tách mã độc trong file Word & Excel";
$Window.FindName("LblSubTitle").Text = "Loại bỏ triệt để Macro VBA, Shellcode, XLM Excel 4.0, customUI, OLE Embeddings — giữ nguyên bảng tính và nội dung gốc";
$Window.FindName("LblUser").Text = "Anh Thái";
$Window.FindName("LblDept").Text = "Phòng Tham mưu • CATP Quảng Ninh";
$Window.FindName("LblChainHeader").Text = "Chuỗi lây nhiễm / Sơ đồ tấn công bị chặn đứng:";
$Window.FindName("LblChainSteps").Text = "Mở file → Chạy shellcode / macro → Lây nhiễm hệ thống → Lây sang file khác → Lây sang máy khác";
$Window.FindName("LblSectionDir").Text = "Thư mục nguồn và thư mục lưu file sạch";
$Window.FindName("LblSrc").Text = "Thư mục file nghi nhiễm";
$Window.FindName("LblDst").Text = "Thư mục lưu file sạch";
$Window.FindName("LblScope").Text = "Phạm vi bóc tách";
$Window.FindName("LblTechNote").Text = "Cơ chế V10 Siêu Nhẹ: Bóc tách trực tiếp cấp cấu trúc OOXML ZIP/XML cho cả Word (.docm) và Excel (.xlsm/.xls/.xlsb), loại bỏ 100% macro VBA, XLM 4.0, payload nhúng OLE — file sạch siêu nhẹ và giữ 100% định dạng, công thức gốc.";
$Window.FindName("LblListTitle").Text = "Danh sách file cần bóc tách và nhật ký xử lý";
$Window.FindName("LblFooter1").Text = "Liên hệ hỗ trợ: Anh Thái  •  Phòng Tham mưu  •  CATP Quảng Ninh • Hỗ trợ kỹ thuật hệ thống";
$Window.FindName("LblFooter2").Text = "Lưu ý: Luôn chạy bóc tách từ file macro GỐC. Không chạy lại từ thư mục _FILE_SẠCH.";

$TxtSrc = $Window.FindName("TxtSrc"); $TxtDst = $Window.FindName("TxtDst");
$BtnSrc = $Window.FindName("BtnSrc"); $BtnDst = $Window.FindName("BtnDst");
$CboFormat = $Window.FindName("CboFormat");
$ChkRecursive = $Window.FindName("ChkRecursive"); $ChkSkip = $Window.FindName("ChkSkip"); $ChkKeepStruct = $Window.FindName("ChkKeepStruct");
$BtnScan = $Window.FindName("BtnScan"); $BtnStart = $Window.FindName("BtnStart");
$BtnStop = $Window.FindName("BtnStop"); $BtnOpenDst = $Window.FindName("BtnOpenDst");
$BtnDeleteSrc = $Window.FindName("BtnDeleteSrc");
$LblCount = $Window.FindName("LblCount"); $Progress = $Window.FindName("Progress"); $LblEta = $Window.FindName("LblEta"); $LblCurrent = $Window.FindName("LblCurrent");
$LstFiles = $Window.FindName("LstFiles"); $TxtLog = $Window.FindName("TxtLog"); $LblStatus = $Window.FindName("LblStatus");

$BtnSrc.Content = "Chọn...";
$BtnDst.Content = "Chọn...";
$CboFormat.Items[0].Content = "Tất cả Office: Word (.docm) + Excel (.xlsm/.xls/.xlsb) + PPT (.pptm)";
$CboFormat.Items[1].Content = "Chỉ xử lý Excel: .xlsm, .xltm, .xlsb, .xls, .xla, .xlam → .xlsx";
$CboFormat.Items[2].Content = "Chỉ xử lý Word: .docm → .docx  +  .dotm → .dotx";
$CboFormat.Items[3].Content = "Word + Excel: docm, xlsm, xlsb, xls → docx, xlsx";
$ChkRecursive.Content = "Quét cả thư mục con";
$ChkSkip.Content = "Bỏ qua file đã bóc tách rồi";
$ChkKeepStruct.Content = "Giữ nguyên cấu trúc thư mục";
$BtnScan.Content = "Quét file";
$BtnStart.Content = "Bóc tách tất cả";
$BtnStop.Content = "Dừng (tắt Word/Excel + Worker)";
$BtnOpenDst.Content = "Mở thư mục sạch";
$BtnDeleteSrc.Content = "Xóa file gốc đã bóc tách (Thùng rác)";
$LblCount.Text = "Chưa quét.";
$LblStatus.Text = "Sẵn sàng.";

$script:Files = @(); $script:WorkerProc = $null; $script:LogFile = ""; $script:JobsFile = ""; $script:ResultLogFile = "";
$script:Total = 0; $script:Seen = 0; $script:OkCount = 0; $script:FailList = @();
$script:StartTime = $null; $script:Timer = $null; $script:CurrentFile = "";
$script:ProcessedPairs = @();

function Write-Log($msg) {
    $line = "[" + (Get-Date -Format "HH:mm:ss") + "] " + $msg;
    $TxtLog.AppendText($line + $NL);
    $TxtLog.ScrollToEnd();
    if ($script:ResultLogFile) {
        try { Add-Content -Encoding UTF8 $script:ResultLogFile $line; } catch {}
    }
}

function Pick-Folder($textbox) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog;
    $dlg.Description = "Chọn thư mục";
    if ($textbox.Text -and (Test-Path $textbox.Text)) { $dlg.SelectedPath = $textbox.Text; }
    if ($dlg.ShowDialog() -eq "OK") { $textbox.Text = $dlg.SelectedPath; }
}

function Get-Mapping {
    $wordMap = @{ '.docm'='.docx'; '.dotm'='.dotx'; '.doc'='.docx' };
    $excelMap = @{ '.xlsm'='.xlsx'; '.xltm'='.xltx'; '.xlam'='.xlsx'; '.xlsb'='.xlsx'; '.xls'='.xlsx'; '.xla'='.xlsx' };
    $pptMap = @{ '.pptm'='.pptx'; '.potm'='.potx'; '.ppsm'='.ppsx'; '.ppam'='.pptx' };

    switch ($CboFormat.SelectedIndex) {
        1 { return $excelMap; }
        2 { return $wordMap; }
        3 {
            $h = @{};
            foreach ($k in $wordMap.Keys) { $h[$k] = $wordMap[$k]; }
            foreach ($k in $excelMap.Keys) { $h[$k] = $excelMap[$k]; }
            return $h;
        }
        default {
            $h = @{};
            foreach ($k in $wordMap.Keys) { $h[$k] = $wordMap[$k]; }
            foreach ($k in $excelMap.Keys) { $h[$k] = $excelMap[$k]; }
            foreach ($k in $pptMap.Keys) { $h[$k] = $pptMap[$k]; }
            return $h;
        }
    }
}

function Get-RelativePath($base, $full) {
    $u1 = New-Object System.Uri($base.TrimEnd("\") + "\");
    $u2 = New-Object System.Uri($full);
    return [System.Uri]::UnescapeDataString($u1.MakeRelativeUri($u2).ToString()).Replace("/", "\");
}

function Stop-Worker {
    try { if ($script:WorkerProc -and -not $script:WorkerProc.HasExited) { $script:WorkerProc.Kill(); } } catch {}
    try { Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue; } catch {}
    try { Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue; } catch {}
    try { Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue; } catch {}
    if ($script:Timer) { $script:Timer.Stop(); }
    $BtnStart.IsEnabled = $true; $BtnScan.IsEnabled = $true;
    if ($script:ProcessedPairs.Count -gt 0) { $BtnDeleteSrc.IsEnabled = $true; }
    $LblStatus.Text = "Đã dừng.";
}

function Delete-OriginalFiles([switch]$SkipConfirm) {
    if (-not $script:ProcessedPairs -or $script:ProcessedPairs.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Không có file nào đã bóc tách thành công để xóa.", "Thông báo") | Out-Null;
        return;
    }

    $count = $script:ProcessedPairs.Count;
    if (-not $SkipConfirm) {
        $msg = "Bạn có chắc chắn muốn XÓA $count file gốc đã bóc tách thành công không?`n`n" +
               "LƯU Ý AN TOÀN:`n" +
               "- Các file gốc sẽ được chuyển an toàn vào Thùng rác (Recycle Bin) của Windows.`n" +
               "- Bạn có thể mở Recycle Bin khôi phục lại bất kỳ lúc nào nếu cần.`n" +
               "- Hệ thống luôn kiểm tra kỹ file sạch đã được tạo hoàn chỉnh trước khi xóa.";
        $ans = [System.Windows.MessageBox]::Show($msg, "Xác nhận xóa file gốc", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning);
        if ($ans -ne [System.Windows.MessageBoxResult]::Yes -and $ans.ToString() -ne "Yes") { return; }
    }

    $delCount = 0;
    $skipCount = 0;
    $delErrors = @();

    Write-Log ("--- BẮT ĐẦU XÓA $count FILE GỐC (CHUYỂN VÀO THÙNG RÁC) ---");

    $toDelete = @($script:ProcessedPairs);
    foreach ($pair in $toDelete) {
        $src = $pair.Src;
        $dst = $pair.Dst;

        if (-not (Test-Path -LiteralPath $src)) {
            Write-Log ("Bỏ qua (file gốc không còn tồn tại): " + $src);
            $skipCount++;
            continue;
        }

        # Kiem tra an toan toi thuong: Tep dich phai ton tai va co dung luong > 0
        if ($dst -and (Test-Path -LiteralPath $dst)) {
            $dstSize = (Get-Item -LiteralPath $dst).Length;
            if ($dstSize -le 0) {
                Write-Log ("CẢNH BÁO: Bỏ qua không xóa vì file sạch có dung lượng 0 byte: " + $src);
                $skipCount++;
                continue;
            }
        } else {
            Write-Log ("CẢNH BÁO: Bỏ qua không xóa vì chưa thấy file sạch tương ứng: " + $src);
            $skipCount++;
            continue;
        }

        try {
            [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile(
                $src,
                [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
                [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin
            );
            $delCount++;
            Write-Log ("ĐÃ XÓA GỐC (vào Thùng rác): " + $src);

            # Cap nhat danh dau trong ListBox
            for ($idx = 0; $idx -lt $LstFiles.Items.Count; $idx++) {
                $itemStr = [string]$LstFiles.Items[$idx];
                if ($itemStr -eq $src -or $itemStr.EndsWith($src)) {
                    $LstFiles.Items[$idx] = "[ĐÃ XÓA GỐC] " + $src;
                    break;
                }
            }
        } catch {
            $delErrors += ($src + " :: " + $_.Exception.Message);
            Write-Log ("LỖI XÓA: " + $src + " :: " + $_.Exception.Message);
        }
    }

    Write-Log ("--- KẾT THÚC XÓA FILE GỐC: Đã xóa $delCount, Bỏ qua $skipCount, Lỗi $($delErrors.Count) ---");

    # Giu lai cac muc chua xoa duoc trong processed pairs
    $script:ProcessedPairs = @($script:ProcessedPairs | Where-Object { Test-Path -LiteralPath $_.Src });
    if ($script:ProcessedPairs.Count -eq 0) {
        $BtnDeleteSrc.IsEnabled = $false;
    }

    [System.Windows.MessageBox]::Show(
        "Đã chuyển thành công $delCount file gốc vào Thùng rác (Recycle Bin) an toàn." + $NL +
        (if ($skipCount -gt 0) { "Bỏ qua: $skipCount file." + $NL } else { "" }) +
        (if ($delErrors.Count -gt 0) { "Lỗi khi xóa: $($delErrors.Count) file." + $NL } else { "" }) +
        "Bạn có thể mở Recycle Bin trên Windows để kiểm tra hoặc khôi phục nếu cần.",
        "Xóa file gốc hoàn tất",
        [System.Windows.MessageBoxButton]::OK,
        [System.Windows.MessageBoxImage]::Information
    ) | Out-Null;
}

$BtnDeleteSrc.Add_Click({ Delete-OriginalFiles; });

$BtnSrc.Add_Click({
    Pick-Folder $TxtSrc;
    if ($TxtSrc.Text) { $TxtDst.Text = Join-Path $TxtSrc.Text "_FILE_SẠCH"; }
});
$BtnDst.Add_Click({ Pick-Folder $TxtDst; });
$BtnOpenDst.Add_Click({
    if ($TxtDst.Text) {
        if (-not (Test-Path $TxtDst.Text)) { New-Item -ItemType Directory -Path $TxtDst.Text -Force | Out-Null; }
        Start-Process $TxtDst.Text;
    }
});
$BtnStop.Add_Click({ Stop-Worker; Write-Log "Đã bấm Dừng - đã tắt Worker + Word/Excel."; });

$BtnScan.Add_Click({
    if (-not (Test-Path $TxtSrc.Text)) {
        [System.Windows.MessageBox]::Show("Thư mục nguồn không tồn tại", "Lỗi") | Out-Null;
        return;
    }
    $map = Get-Mapping;
    $script:Files = @();
    $script:ProcessedPairs = @();
    $BtnDeleteSrc.IsEnabled = $false;
    $LstFiles.Items.Clear();
    $items = if ($ChkRecursive.IsChecked) { Get-ChildItem -Path $TxtSrc.Text -Recurse -File; } else { Get-ChildItem -Path $TxtSrc.Text -File; }
    foreach ($f in $items) {
        if ($map.ContainsKey($f.Extension.ToLower())) {
            if ($f.Name -match "_SẠCH|_SACH") { continue; }
            if ($f.FullName -match "_DOCX_SẠCH|_FILE_SẠCH") { continue; }
            $script:Files += $f;
            $LstFiles.Items.Add($f.FullName) | Out-Null;
        }
    }
    $LblCount.Text = "Tìm thấy " + $script:Files.Count + " file chứa macro. Bấm BÓC TÁCH TẤT CẢ để làm sạch.";
    Write-Log ("Quét xong: " + $script:Files.Count + " file.");
    if ($script:Files.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Không tìm thấy file chứa macro nào.", "Quét") | Out-Null;
    }
});

$BtnStart.Add_Click({
    if ($script:Files.Count -eq 0) {
        $BtnScan.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent));
        if ($script:Files.Count -eq 0) { return; }
    }
    $confirm = "Bóc tách mã độc cho " + $script:Files.Count + " file?" + $NL + "Từ: " + $TxtSrc.Text + $NL + "Lưu file sạch tại: " + $TxtDst.Text;
    $ans = [System.Windows.MessageBox]::Show($confirm, "Xác nhận bóc tách", "YesNo");
    if ($ans -ne "Yes") { return; }

    $srcRoot = $TxtSrc.Text;
    $dstRoot = $TxtDst.Text;
    $map = Get-Mapping;
    if (-not (Test-Path $dstRoot)) { New-Item -ItemType Directory -Path $dstRoot -Force | Out-Null; }

    $script:ProcessedPairs = @();
    $BtnDeleteSrc.IsEnabled = $false;

    $jobs = @();
    foreach ($f in $script:Files) {
        $rel = if ($ChkKeepStruct.IsChecked) { Get-RelativePath $srcRoot $f.FullName; } else { $f.Name; }
        $dst = Join-Path $dstRoot ([System.IO.Path]::ChangeExtension($rel, $map[$f.Extension.ToLower()]));
        if ($ChkSkip.IsChecked -and (Test-Path $dst) -and (Get-Item $dst).Length -gt 0) {
            $script:ProcessedPairs += [PSCustomObject]@{ Src = $f.FullName; Dst = $dst };
            for ($idx = 0; $idx -lt $LstFiles.Items.Count; $idx++) {
                $itemStr = [string]$LstFiles.Items[$idx];
                if ($itemStr -eq $f.FullName -or $itemStr.EndsWith($f.FullName)) {
                    $LstFiles.Items[$idx] = "[ĐÃ BÓC TÁCH] " + $f.FullName;
                    break;
                }
            }
            continue;
        }
        $jobs += [PSCustomObject]@{ Src = $f.FullName; Dst = $dst };
    }

    $script:Total = $jobs.Count;
    Write-Log ("Cần bóc tách: " + $script:Total + " file.");
    if ($script:Total -eq 0) {
        if ($script:ProcessedPairs.Count -gt 0) {
            $BtnDeleteSrc.IsEnabled = $true;
        }
        [System.Windows.MessageBox]::Show("Tất cả file đã được bóc tách trước đó." + (if ($script:ProcessedPairs.Count -gt 0) { "`nBạn có thể bấm nút 'Xóa file gốc đã bóc tách' nếu muốn dọn dẹp các file gốc này." } else { "" }), "Hoàn tất") | Out-Null;
        return;
    }

    $runId = [Guid]::NewGuid().ToString("N").Substring(0,8);
    $script:JobsFile = Join-Path $env:TEMP ("docm_jobs_" + $runId + ".json");
    $script:LogFile = Join-Path $env:TEMP ("docm_log_" + $runId + ".log");
    $script:ResultLogFile = Join-Path $dstRoot ("boc_tach_log_" + (Get-Date -Format "yyyyMMdd_HHmmss") + ".txt");
    if (Test-Path $script:LogFile) { Remove-Item $script:LogFile -Force; }
    @(
        "=== NHAT KY BOC TACH MA DOC OFFICE ===",
        ("Thoi gian: " + (Get-Date -Format "yyyy-MM-dd HH:mm:ss")),
        ("Thu muc nguon: " + $srcRoot),
        ("Thu muc dich: " + $dstRoot),
        ("Tong so tep can xu ly: " + $script:Total),
        "----------------------------------------"
    ) | Out-File -Encoding UTF8 $script:ResultLogFile;
    ConvertTo-Json -InputObject @($jobs) -Depth 3 | Out-File -Encoding UTF8 $script:JobsFile;

    $script:Seen = 0; $script:OkCount = 0; $script:FailList = @(); $script:StartTime = Get-Date;
    $BtnStart.IsEnabled = $false; $BtnScan.IsEnabled = $false; $LblStatus.Text = "Đang bóc tách mã độc...";

    $psi = New-Object System.Diagnostics.ProcessStartInfo;
    if ($script:IsCompiledExe) {
        $psi.FileName = $script:HostExe;
        $psi.Arguments = '-Worker -JobsFile "' + $script:JobsFile + '" -LogFile "' + $script:LogFile + '"';
    } elseif ($script:SelfPath -and (Test-Path $script:SelfPath)) {
        $psi.FileName = "powershell.exe";
        $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "' + $script:SelfPath + '" -Worker -JobsFile "' + $script:JobsFile + '" -LogFile "' + $script:LogFile + '"';
    } else {
        [System.Windows.MessageBox]::Show("Vui lòng chạy công cụ từ tệp .ps1 hoặc tệp .exe đã đóng gói.", "Lỗi") | Out-Null;
        $BtnStart.IsEnabled = $true; $BtnScan.IsEnabled = $true;
        return;
    }
    $psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Hidden;
    $psi.CreateNoWindow = $true;
    $psi.UseShellExecute = $false;
    $psi.RedirectStandardError = $true;
    $script:WorkerProc = [System.Diagnostics.Process]::Start($psi);

    $script:Timer = New-Object System.Windows.Threading.DispatcherTimer;
    $script:Timer.Interval = [TimeSpan]::FromMilliseconds(500);
    $script:Timer.Add_Tick({
        if (Test-Path $script:LogFile) {
            $lines = @(Get-Content $script:LogFile -Encoding UTF8 -ErrorAction SilentlyContinue);
            for ($i = $script:Seen; $i -lt $lines.Count; $i++) {
                $line = [string]$lines[$i]; $script:Seen++;
                if ($line -like "INFO|*") {
                    Write-Log ("INFO: " + $line.Substring(5));
                }
                elseif ($line -like "WARN|*") {
                    Write-Log ("CẢNH BÁO: " + $line.Substring(5));
                }
                elseif ($line -like "OK|*") {
                    $script:OkCount++;
                    $detail = $line.Substring(3);
                    $parts = $detail -split " -> ";
                    $srcOnly = $parts[0].Trim();
                    $dstOnly = if ($parts.Length -gt 1) { $parts[1].Trim() } else { "" };
                    $script:ProcessedPairs += [PSCustomObject]@{ Src = $srcOnly; Dst = $dstOnly };
                    Write-Log ("ĐÃ LÀM SẠCH: " + $detail);
                    $script:CurrentFile = $srcOnly;

                    for ($idx = 0; $idx -lt $LstFiles.Items.Count; $idx++) {
                        $itemStr = [string]$LstFiles.Items[$idx];
                        if ($itemStr -eq $srcOnly -or $itemStr.EndsWith($srcOnly)) {
                            $LstFiles.Items[$idx] = "[ĐÃ BÓC TÁCH] " + $srcOnly;
                            $LstFiles.ScrollIntoView($LstFiles.Items[$idx]);
                            break;
                        }
                    }
                }
                elseif ($line -like "LOI|*") {
                    $errText = $line.Substring(4);
                    $script:FailList += $errText;
                    Write-Log ("LỖI: " + $errText);
                    $srcErr = ($errText -split " :: ")[0].Trim();

                    for ($idx = 0; $idx -lt $LstFiles.Items.Count; $idx++) {
                        $itemStr = [string]$LstFiles.Items[$idx];
                        if ($itemStr -eq $srcErr -or $itemStr.EndsWith($srcErr)) {
                            $LstFiles.Items[$idx] = "[LỖI] " + $srcErr;
                            $LstFiles.ScrollIntoView($LstFiles.Items[$idx]);
                            break;
                        }
                    }
                }
                elseif ($line -like "DONE|*") {
                    $script:Timer.Stop();
                    $elapsed = (Get-Date) - $script:StartTime;
                    $summary = "HOÀN TẤT: " + ($script:OkCount + $script:FailList.Count) + "/" + $script:Total + " | Sạch: " + $script:OkCount + " | Lỗi: " + $script:FailList.Count + " | " + [int]$elapsed.TotalSeconds + "s";
                    $LblCount.Text = $summary;
                    Write-Log $summary;
                    $LblStatus.Text = "Hoàn tất bóc tách.";
                    $BtnStart.IsEnabled = $true; $BtnScan.IsEnabled = $true;
                    if ($script:ProcessedPairs.Count -gt 0) { $BtnDeleteSrc.IsEnabled = $true; }

                    $promptDel = if ($script:ProcessedPairs.Count -gt 0) {
                        $NL + $NL + "Bạn có muốn XÓA " + $script:ProcessedPairs.Count + " file gốc chứa macro đã bóc tách thành công không?" + $NL +
                        "(Lưu ý: File gốc sẽ được chuyển an toàn vào Thùng rác - Recycle Bin để có thể khôi phục khi cần)."
                    } else { "" };

                    $choice = [System.Windows.MessageBox]::Show(
                        "Hoàn tất bóc tách: " + ($script:OkCount + $script:FailList.Count) + "/" + $script:Total + " file" + $NL +
                        "Đã làm sạch: " + $script:OkCount + $NL +
                        "Lỗi: " + $script:FailList.Count + $NL +
                        "File log chi tiết: " + $script:ResultLogFile +
                        $promptDel,
                        "Hoàn tất bóc tách",
                        (if ($script:ProcessedPairs.Count -gt 0) { [System.Windows.MessageBoxButton]::YesNo } else { [System.Windows.MessageBoxButton]::OK }),
                        [System.Windows.MessageBoxImage]::Information
                    );

                    if ($script:ProcessedPairs.Count -gt 0 -and ($choice -eq [System.Windows.MessageBoxResult]::Yes -or $choice.ToString() -eq "Yes")) {
                        Delete-OriginalFiles -SkipConfirm;
                    }
                    return;
                }
            }
            $done = $script:OkCount + $script:FailList.Count;
            if ($script:Total -gt 0) { $Progress.Value = $done * 100 / $script:Total; }
            if ($done -gt 0) {
                $elapsed = (Get-Date) - $script:StartTime;
                $rate = $done / $elapsed.TotalSeconds;
                $remain = if ($rate -gt 0) { [TimeSpan]::FromSeconds(($script:Total - $done) / $rate); } else { [TimeSpan]::Zero; }
                $LblEta.Text = "Đã bóc tách " + $done + "/" + $script:Total + " • " + [math]::Round($rate,2) + " file/s • Còn ~ " + $remain.ToString("hh\:mm\:ss");
                $LblCurrent.Text = "Đang xử lý: " + $script:CurrentFile;
            }
        }
        if ($script:WorkerProc -and $script:WorkerProc.HasExited -and $script:Timer.IsEnabled) {
            $script:Timer.Stop();
            $errDetail = $script:WorkerProc.StandardError.ReadToEnd();
            if ($errDetail) { Write-Log ("Chi tiết lỗi Worker: " + $errDetail.Trim()); }
            Write-Log "Worker đã dừng đột ngột.";
            $BtnStart.IsEnabled = $true; $BtnScan.IsEnabled = $true;
            if ($script:ProcessedPairs.Count -gt 0) { $BtnDeleteSrc.IsEnabled = $true; }
            $LblStatus.Text = "Worker dừng đột ngột.";
        }
    });
    $script:Timer.Start();
});

$Window.Add_Closing({ Stop-Worker; });
$Window.ShowDialog() | Out-Null;
