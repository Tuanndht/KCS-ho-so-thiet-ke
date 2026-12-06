# Ghi lai TOAN BO bang So loi lap lai theo danh sach moi (dung khi chen/sua dong giua cac muc).
# Cach dung:
#   powershell -NoProfile -File ".claude\tools\ghi-lai-so-loi.ps1" -Data "<danh-sach.json>"
# danh-sach.json (UTF-8): [ ["A","THUYET MINH"], ["A1","<mo ta loi>"], ..., ["B","BAN VE"], ["B1","..."] ]
#   - Dong co cot # la 1 chu cai (A, B, C, D) la dong tieu de muc: tu to dam, to nen.
#   - Ma cu giu nguyen, dong moi lay ma ke tiep cuoi muc (khong danh so lai).
param([Parameter(Mandatory=$true)][string]$Data, [string]$File = '')
$ErrorActionPreference = 'Stop'
if (-not $File) { $File = Join-Path $PSScriptRoot '..\..\00-CHUNG\04-Loi lap lai\So loi lap lai.docx' }
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$File = [System.IO.Path]::GetFullPath($File)
$tools = Split-Path -Parent $MyInvocation.MyCommand.Path

function Edit-Doc([scriptblock]$act) {
  try { $zip = [System.IO.Compression.ZipFile]::Open($File, 'Update') } catch { "!! KHONG MO DUOC (file dang mo trong Word?): $File"; exit 1 }
  try {
    $e = $zip.GetEntry('word/document.xml')
    $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8); $txt = $sr.ReadToEnd(); $sr.Close()
    $xml = New-Object System.Xml.XmlDocument; $xml.PreserveWhitespace = $true; $xml.LoadXml($txt)
    $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable); $ns.AddNamespace('w', $WNS)
    $tbl = @($xml.SelectNodes('/w:document/w:body/w:tbl', $ns)) | Select-Object -Last 1
    & $act $xml $ns $tbl
    $e.Delete(); $ne = $zip.CreateEntry('word/document.xml')
    $sw = New-Object System.IO.StreamWriter($ne.Open(), (New-Object System.Text.UTF8Encoding($false))); $xml.Save($sw); $sw.Close()
  } finally { $zip.Dispose() }
}

# 1. Xoa cac dong cu, giu dong tieu de bang va 1 dong mau (trong, khong to nen)
Edit-Doc {
  param($xml, $ns, $tbl)
  $trs = @($tbl.SelectNodes('w:tr', $ns))
  for ($i = 2; $i -lt $trs.Count; $i++) { [void]$tbl.RemoveChild($trs[$i]) }
  foreach ($t in @($trs[1].SelectNodes('.//w:t', $ns))) { $t.InnerText = '' }
  foreach ($s in @($trs[1].SelectNodes('.//w:tcPr/w:shd', $ns))) { [void]$s.ParentNode.RemoveChild($s) }
  foreach ($b in @($trs[1].SelectNodes('.//w:rPr/w:b', $ns))) { [void]$b.ParentNode.RemoveChild($b) }
}
# 2. Ghi lai danh sach
& powershell -NoProfile -File (Join-Path $tools 'them-dong-word.ps1') -File $File -Data $Data
if ($LASTEXITCODE) { exit 1 }
# 3. To dam, to nen dong tieu de muc
Edit-Doc {
  param($xml, $ns, $tbl)
  foreach ($tr in @($tbl.SelectNodes('w:tr', $ns))) {
    $tcs = @($tr.SelectNodes('w:tc', $ns))
    if ($tcs.Count -lt 2 -or $tcs[0].InnerText.Trim() -notmatch '^[A-Z]$') { continue }
    foreach ($tc in $tcs) {
      $pr = $tc.SelectSingleNode('w:tcPr', $ns)
      if (-not $pr) { $pr = $xml.CreateElement('w', 'tcPr', $WNS); [void]$tc.PrependChild($pr) }
      $sh = $xml.CreateElement('w', 'shd', $WNS); [void]$sh.SetAttribute('val', $WNS, 'clear'); [void]$sh.SetAttribute('color', $WNS, 'auto'); [void]$sh.SetAttribute('fill', $WNS, 'E7EEF6'); [void]$pr.AppendChild($sh)
      foreach ($r in @($tc.SelectNodes('.//w:r', $ns))) {
        $rpr = $r.SelectSingleNode('w:rPr', $ns)
        if (-not $rpr) { $rpr = $xml.CreateElement('w', 'rPr', $WNS); [void]$r.PrependChild($rpr) }
        [void]$rpr.AppendChild($xml.CreateElement('w', 'b', $WNS))
      }
    }
  }
}
"OK: da ghi lai So loi lap lai"
