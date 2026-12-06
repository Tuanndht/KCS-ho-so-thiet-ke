# Them dong vao bang CUOI CUNG cua file Word (so theo doi KCS, so loi lap lai...).
# Cach dung:
#   powershell -NoProfile -File ".claude\tools\them-dong-word.ps1" -File "<so.docx>" -Data "<dong.json>"
# dong.json (UTF-8): mang cac dong, moi dong la mang gia tri theo thu tu cot, vd:
#   [ ["1", "22/11/2026", "Ket cau cau", "..."] ]
# - Neu dong cuoi cua bang dang trong (dong mau) thi dien vao dong do, nguoc lai sao chep dong cuoi va them moi.
# - Xuong dong trong o: dung \n.  Cot "#"/"STT" dau tien: neu gia tri la "auto" thi tu danh so.
param([Parameter(Mandatory=$true)][string]$File, [Parameter(Mandatory=$true)][string]$Data)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$XNS = 'http://www.w3.org/XML/1998/namespace'

$rows = Get-Content -Raw -Encoding UTF8 $Data | ConvertFrom-Json
if ($rows.Count -gt 0 -and -not ($rows[0] -is [array])) { $rows = @(,$rows) }

$File = [System.IO.Path]::GetFullPath($File)
try { $zip = [System.IO.Compression.ZipFile]::Open($File, 'Update') } catch { "!! KHONG MO DUOC (file dang mo trong Word?): $File"; exit 1 }
try {
  $e = $zip.GetEntry('word/document.xml')
  $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8); $txt = $sr.ReadToEnd(); $sr.Close()
  $xml = New-Object System.Xml.XmlDocument; $xml.PreserveWhitespace = $true; $xml.LoadXml($txt)
  $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable); $ns.AddNamespace('w', $WNS)
  $tbl = @($xml.SelectNodes('/w:document/w:body/w:tbl', $ns)) | Select-Object -Last 1
  if (-not $tbl) { throw 'Khong tim thay bang trong file.' }

  function Set-Cell($tc, [string]$text) {
    $ps = @($tc.SelectNodes('w:p', $ns)); $p = $ps[0]
    for ($i = 1; $i -lt $ps.Count; $i++) { [void]$tc.RemoveChild($ps[$i]) }
    $rpr = $p.SelectSingleNode('.//w:r/w:rPr', $ns); if ($rpr) { $rpr = $rpr.CloneNode($true) }
    foreach ($r in @($p.SelectNodes('w:r | w:hyperlink | w:fldSimple', $ns))) { [void]$p.RemoveChild($r) }
    $r = $xml.CreateElement('w', 'r', $WNS); if ($rpr) { [void]$r.AppendChild($rpr) }
    $lines = $text -split '\\n|\r?\n'
    for ($i = 0; $i -lt $lines.Count; $i++) {
      if ($i -gt 0) { [void]$r.AppendChild($xml.CreateElement('w', 'br', $WNS)) }
      $t = $xml.CreateElement('w', 't', $WNS); $t.InnerText = $lines[$i]
      $a = $xml.CreateAttribute('xml', 'space', $XNS); $a.Value = 'preserve'; [void]$t.Attributes.Append($a)
      [void]$r.AppendChild($t)
    }
    [void]$p.AppendChild($r)
  }

  $added = 0
  foreach ($vals in $rows) {
    $trs = @($tbl.SelectNodes('w:tr', $ns)); $last = $trs[-1]
    $isHeader = $last.SelectSingleNode('w:trPr/w:tblHeader', $ns)
    if (-not $isHeader -and $last.InnerText.Trim() -eq '' ) { $target = $last }
    elseif (-not $isHeader -and $trs.Count -gt 1 -and ($last.SelectNodes('w:tc', $ns) | Select-Object -Skip 1 | ForEach-Object { $_.InnerText.Trim() }) -join '' -eq '') { $target = $last }
    else { $target = $last.CloneNode($true); $hp = $target.SelectSingleNode('w:trPr/w:tblHeader', $ns); if ($hp) { [void]$hp.ParentNode.RemoveChild($hp) }; [void]$tbl.AppendChild($target) }
    $tcs = @($target.SelectNodes('w:tc', $ns))
    $dataRows = @($tbl.SelectNodes('w:tr', $ns) | Where-Object { -not $_.SelectSingleNode('w:trPr/w:tblHeader', $ns) })
    for ($c = 0; $c -lt $tcs.Count; $c++) {
      $v = if ($c -lt $vals.Count) { [string]$vals[$c] } else { '' }
      if ($c -eq 0 -and $v -eq 'auto') { $v = [string]$dataRows.Count }
      Set-Cell $tcs[$c] $v
    }
    $added++
  }
  $e.Delete(); $ne = $zip.CreateEntry('word/document.xml')
  $sw = New-Object System.IO.StreamWriter($ne.Open(), (New-Object System.Text.UTF8Encoding($false))); $sw.Write($xml.OuterXml); $sw.Close()
} finally { $zip.Dispose() }
"OK: them $added dong vao $File"
