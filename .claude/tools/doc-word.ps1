# Doc noi dung file Word (.docx) ra van ban de Claude su dung.
# Cach dung: powershell -NoProfile -File doc-word.ps1 "<file.docx hoac thu muc>"
# - Heading -> #, ##, ###; bang -> | a | b |; danh sach tu dong -> "- "
# - Bo qua noi dung da xoa (track changes), lay noi dung da them.
param([Parameter(Mandatory=$true)][string]$Path)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function Get-ParaText($p, $ns) {
  $sb = New-Object System.Text.StringBuilder
  foreach ($n in $p.SelectNodes('.//w:t | .//w:tab | .//w:br', $ns)) {
    if ($n.LocalName -eq 't') { [void]$sb.Append($n.InnerText) }
    elseif ($n.LocalName -eq 'tab') { [void]$sb.Append("`t") }
    else { [void]$sb.Append(' ') }
  }
  $sb.ToString()
}

function Read-Docx([string]$file) {
  $zip = [System.IO.Compression.ZipFile]::OpenRead($file)
  try {
    $entry = $zip.GetEntry('word/document.xml')
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    $xml = New-Object System.Xml.XmlDocument; $xml.LoadXml($sr.ReadToEnd()); $sr.Close()
  } finally { $zip.Dispose() }
  $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable); $ns.AddNamespace('w', $W)
  $out = New-Object System.Collections.Generic.List[string]
  $body = $xml.SelectSingleNode('/w:document/w:body', $ns)
  foreach ($el in $body.ChildNodes) {
    if ($el.LocalName -eq 'p') {
      $t = Get-ParaText $el $ns
      $style = $el.SelectSingleNode('w:pPr/w:pStyle/@w:val', $ns)
      $lvl = $el.SelectSingleNode('w:pPr/w:outlineLvl/@w:val', $ns)
      $num = $el.SelectSingleNode('w:pPr/w:numPr', $ns)
      $h = 0
      if ($style -and $style.Value -match '(?i)^(heading|Heading|u)?\s*([1-6])$') { $h = [int]$Matches[2] }
      elseif ($style -and $style.Value -match '(?i)heading\s*([1-6])') { $h = [int]$Matches[1] }
      elseif ($lvl) { $h = [int]$lvl.Value + 1 }
      if ($t.Trim() -eq '') { continue }
      if ($h -gt 0) { $out.Add(''); $out.Add(('#' * $h) + ' ' + $t.Trim()) }
      elseif ($num) { $out.Add('- ' + $t.Trim()) }
      else { $out.Add($t) }
    } elseif ($el.LocalName -eq 'tbl') {
      $out.Add('')
      $first = $true
      foreach ($tr in $el.SelectNodes('w:tr', $ns)) {
        $cells = @()
        foreach ($tc in $tr.SelectNodes('w:tc', $ns)) {
          $ps = @(); foreach ($p in $tc.SelectNodes('.//w:p', $ns)) { $x = (Get-ParaText $p $ns).Trim(); if ($x) { $ps += $x } }
          $cells += (($ps -join ' / ') -replace '\|', '/')
        }
        $out.Add('| ' + ($cells -join ' | ') + ' |')
        if ($first) { $out.Add('|' + (' --- |' * $cells.Count)); $first = $false }
      }
      $out.Add('')
    }
  }
  $out
}

$files = if ((Get-Item $Path).PSIsContainer) { Get-ChildItem $Path -Filter *.docx -Recurse | Where-Object { $_.Name -notlike '~$*' } | Sort-Object FullName } else { Get-Item $Path }
foreach ($f in $files) {
  "===== FILE: $($f.FullName)  (sua lan cuoi: $($f.LastWriteTime.ToString('yyyy-MM-dd HH:mm'))) ====="
  try { Read-Docx $f.FullName } catch { "!! KHONG DOC DUOC: $($_.Exception.Message) (file dang mo/khoa?)" }
  ''
}
