# Tạo phiếu KCS (Word) từ mẫu 00-CHUNG\03-Mau\Phieu KCS.docx và file dữ liệu JSON.
# Cách dùng:
#   powershell -NoProfile -File ".claude\tools\tao-phieu-kcs.ps1" -Data "<du-lieu.json>" -Out "<phieu.docx>" [-Template "<mau.docx>"]
#
# JSON (UTF-8):
# {
#   "info": { "MA_DA":"", "DU_AN":"", "HANG_MUC":"", "HANG_MUC_MA":"", "BUOC_TK":"", "LAN":"1", "LAN_NOP":"",
#             "NGAY_KIEM":"", "NGAY_SO":"yyyymmdd", "NGUOI_LAP":"", "NGUOI_KCS":"", "QUY_TAC":"", "CHUA_KIEM":"" },
#   "loi": [ { "noi_dung":"", "kiem_tra":"", "muc":"A|B|C|NV", "trang_thai":"O|C" } ],
#   (noi_dung: ghi số trang ngay sau từng ý, vd "trắc dọc Km0+22.64 (tr.8)")
#   (kiem_tra: cách kiểm / số tính lại / điều khoản tiêu chuẩn; trang_thai: O = mở, C = đóng, bỏ trống = O)
#   "doi_chieu": [ { "thong_so":"", "thuyet_minh":"", "ban_ve":"", "bang_tinh":"", "khoi_luong":"", "ket_luan":"" } ]
# }
# - Lỗi được tự sắp xếp theo A, B, C, NV, tự đánh STT, tự đếm số lượng.
# - Xuống dòng trong nội dung: dùng \n.
param(
  [Parameter(Mandatory=$true)][string]$Data,
  [Parameter(Mandatory=$true)][string]$Out,
  [string]$Template = ''
)
$ErrorActionPreference = 'Stop'
if (-not $Template) { $Template = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) '..\..\00-CHUNG\03-Mau\Phieu KCS.docx' }
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

$d = Get-Content -Raw -Encoding UTF8 $Data | ConvertFrom-Json
$order = @{ 'A' = 1; 'B' = 2; 'C' = 3; 'NV' = 4 }
$i0 = 0
$loi = @($d.loi | Where-Object { $_ } | ForEach-Object { $i0++; $_ | Add-Member -NotePropertyName '__i' -NotePropertyValue $i0 -Force -PassThru } |
  Sort-Object @{ Expression = { $m = "$($_.muc)".Trim().ToUpper(); if ($order.ContainsKey($m)) { $order[$m] } else { 9 } } }, @{ Expression = { $_.__i } })   # giu thu tu goc trong cung muc
$dc = @($d.doi_chieu | Where-Object { $_ })

# ----- gia tri chung -----
$vals = @{}
if ($d.info) { foreach ($p in $d.info.PSObject.Properties) { $vals[$p.Name] = "$($p.Value)" } }
foreach ($k in 'A','B','C','NV') { $vals["SL_$k"] = [string]@($loi | Where-Object { "$($_.muc)".Trim().ToUpper() -eq $k }).Count }
$vals['SL_TONG'] = [string]$loi.Count

# ----- mo mau -----
$Out = [System.IO.Path]::GetFullPath($Out)
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null
Copy-Item -LiteralPath ([System.IO.Path]::GetFullPath($Template)) -Destination $Out -Force
$zip = [System.IO.Compression.ZipFile]::Open($Out, 'Update')
$parts = @('word/document.xml') + @($zip.Entries | Where-Object { $_.FullName -match '^word/(header|footer)\d*\.xml$' } | ForEach-Object { $_.FullName })

function Set-Preserve($el) { if (-not $el.HasAttribute('xml:space')) { $a = $el.OwnerDocument.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace'); $a.Value = 'preserve'; [void]$el.Attributes.Append($a) } }
function Merge-Placeholders($xml, $ns) {
  # Word co the tach "{{ABC}}" thanh nhieu run -> gop text cua doan vao run dau
  foreach ($p in @($xml.SelectNodes('//w:p', $ns))) {
    $ts = @($p.SelectNodes('.//w:t', $ns)); if ($ts.Count -lt 2) { continue }
    $all = ($ts | ForEach-Object { $_.InnerText }) -join ''
    if ($all -notmatch '\{\{') { continue }
    $broken = $false
    foreach ($t in $ts) { $x = $t.InnerText; if (([regex]::Matches($x, '\{\{').Count -ne [regex]::Matches($x, '\}\}').Count) -or $x -match '^\}|\{$') { $broken = $true } }
    if (-not $broken) { continue }
    # gop cac w:t lien tiep chua phan placeholder bi tach
    $buf = $null
    foreach ($t in $ts) {
      if ($buf) { $buf.InnerText += $t.InnerText; $t.InnerText = ''; if ($buf.InnerText -notmatch '\{\{[^}]*$|\{$') { $buf = $null } }
      elseif ($t.InnerText -match '\{\{[^}]*$|\{$') { $buf = $t; Set-Preserve $buf }
    }
  }
}
function Set-T($t, [string]$text) {
  $lines = $text -split '\\n|\r?\n'
  $t.InnerText = $lines[0]; Set-Preserve $t
  $prev = $t
  for ($i = 1; $i -lt $lines.Count; $i++) {
    $br = $t.OwnerDocument.CreateElement('w', 'br', $WNS); $nt = $t.OwnerDocument.CreateElement('w', 't', $WNS)
    $nt.InnerText = $lines[$i]; Set-Preserve $nt
    [void]$t.ParentNode.InsertAfter($br, $prev); [void]$t.ParentNode.InsertAfter($nt, $br); $prev = $nt
  }
}
function Fill-Node($node, $ns, [hashtable]$map) {
  foreach ($t in @($node.SelectNodes('.//w:t', $ns))) {
    $x = $t.InnerText; if ($x -notmatch '\{\{') { continue }
    $y = [regex]::Replace($x, '\{\{([A-Z_0-9]+)\}\}', { param($m) if ($map.ContainsKey($m.Groups[1].Value)) { $map[$m.Groups[1].Value] } else { $m.Value } })
    if ($y -ne $x) { Set-T $t $y }
  }
}
function Expand-Row($xml, $ns, [string]$key, $items, [scriptblock]$toMap, [string]$shadeKey) {
  $tr = $null
  foreach ($r in @($xml.SelectNodes('//w:tr', $ns))) { if ($r.InnerText -match [regex]::Escape("{{$key}}")) { $tr = $r; break } }
  if (-not $tr) { return }
  $shadeIdx = -1
  if ($shadeKey) { $tcs = @($tr.SelectNodes('w:tc', $ns)); for ($i = 0; $i -lt $tcs.Count; $i++) { if ($tcs[$i].InnerText -match [regex]::Escape("{{$shadeKey}}")) { $shadeIdx = $i } } }
  $n = 0
  foreach ($it in $items) {
    $n++; $map = & $toMap $it $n
    $c = $tr.CloneNode($true); Fill-Node $c $ns $map
    if ($shadeIdx -ge 0) {
      $fill = @{ 'A' = 'FF9999'; 'B' = 'FFE699'; 'NV' = 'E0E0E0' }[$map[$shadeKey].Trim().ToUpper()]
      if ($fill) {
        $tc = @($c.SelectNodes('w:tc', $ns))[$shadeIdx]; $pr = $tc.SelectSingleNode('w:tcPr', $ns)
        if (-not $pr) { $pr = $xml.CreateElement('w', 'tcPr', $WNS); [void]$tc.PrependChild($pr) }
        $old = $pr.SelectSingleNode('w:shd', $ns); if ($old) { [void]$pr.RemoveChild($old) }
        $shd = $xml.CreateElement('w', 'shd', $WNS); [void]$shd.SetAttribute('val', $WNS, 'clear'); [void]$shd.SetAttribute('color', $WNS, 'auto'); [void]$shd.SetAttribute('fill', $WNS, $fill)
        $after = $pr.SelectSingleNode('w:tcW', $ns); if ($after) { [void]$pr.InsertAfter($shd, $after) } else { [void]$pr.PrependChild($shd) }
      }
    }
    [void]$tr.ParentNode.InsertBefore($c, $tr)
  }
  if ($n -eq 0) {
    $map = & $toMap $null 0; Fill-Node $tr $ns $map   # giu 1 dong trong
  } else { [void]$tr.ParentNode.RemoveChild($tr) }
}

$left = @()
foreach ($pn in $parts) {
  $e = $zip.GetEntry($pn)
  $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8); $txt = $sr.ReadToEnd(); $sr.Close()
  $xml = New-Object System.Xml.XmlDocument; $xml.PreserveWhitespace = $true; $xml.LoadXml($txt)
  $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable); $ns.AddNamespace('w', $WNS)
  Merge-Placeholders $xml $ns

  Expand-Row $xml $ns 'NOI_DUNG' $loi {
    param($it, $n)
    if (-not $it) { return @{ STT=''; NOI_DUNG='(Không có lỗi)'; KIEM_TRA=''; MUC=''; TRANG_THAI='' } }
    $kt = if ("$($it.kiem_tra)") { "$($it.kiem_tra)" } else { "$($it.can_cu)" }
    $tt = "$($it.trang_thai)".Trim()
    $tt = if ($tt -match '^(C|Đóng|Dong)$') { 'C' } else { 'O' }
    @{ STT="$n"; NOI_DUNG="$($it.noi_dung)"; KIEM_TRA=$kt; MUC="$($it.muc)".Trim().ToUpper(); TRANG_THAI=$tt }
  } 'MUC'
  Expand-Row $xml $ns 'DC_THONG_SO' $dc {
    param($it, $n)
    if (-not $it) { return @{ DC_STT=''; DC_THONG_SO='(Không có thông số lệch hoặc không đối chiếu)'; DC_TM=''; DC_BV=''; DC_BT=''; DC_KL=''; DC_KET_LUAN='' } }
    @{ DC_STT="$n"; DC_THONG_SO="$($it.thong_so)"; DC_TM="$($it.thuyet_minh)"; DC_BV="$($it.ban_ve)"; DC_BT="$($it.bang_tinh)"; DC_KL="$($it.khoi_luong)"; DC_KET_LUAN="$($it.ket_luan)" }
  } ''
  Fill-Node $xml.DocumentElement $ns $vals
  $left += [regex]::Matches($xml.DocumentElement.InnerText, '\{\{[A-Z_0-9]+\}\}') | ForEach-Object { $_.Value }

  $e.Delete(); $ne = $zip.CreateEntry($pn)
  $sw = New-Object System.IO.StreamWriter($ne.Open(), (New-Object System.Text.UTF8Encoding($false))); $sw.Write($xml.OuterXml); $sw.Close()
}
$zip.Dispose()
"OK: $Out"
"Loi: $($loi.Count) (A=$($vals.SL_A), B=$($vals.SL_B), C=$($vals.SL_C), NV=$($vals.SL_NV)); Doi chieu: $($dc.Count) dong"
if ($left) { "CANH BAO - con o giu cho chua dien: " + (($left | Sort-Object -Unique) -join ', ') }
