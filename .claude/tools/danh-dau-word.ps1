# Danh dau KCS truc tiep tren BAN SAO file Word (.docx) - khong sua file goc.
# Cach dung:
#   powershell -NoProfile -ExecutionPolicy Bypass -File ".claude\tools\danh-dau-word.ps1" -In "<goc.docx>" -Out "<ban sao KCS.docx>" -Data "<marks.json>"
# marks.json (UTF-8): mang cac muc
#   { "tim": "<doan van ban can danh dau>", "kieu": "vang" | "het_hieu_luc",
#     "them": "<chu chen ngay sau doan, in dam>" (tuy chon), "lan": 1 | "tat_ca" (mac dinh 1 = lan xuat hien dau) }
#   kieu "vang"         : to nen vang + in dam (loi chinh ta, logic, sot du an khac, ky thuat, [CAN XAC MINH])
#   kieu "het_hieu_luc" : gach ngang + to nen do (van ban het hieu luc); "them" = van ban thay the (in dam)
#   "them" voi kieu "vang" cung in dam + nen vang (vd " [CẦN XÁC MINH]").
# Tim trong moi doan van (ke ca trong bang), noi cac run lai de tim, tach run tai bien doan tim.
# Ket qua: in so muc tim thay / KHONG THAY de nguoi dung sua chuoi "tim".
param([Parameter(Mandatory=$true)][string]$In, [Parameter(Mandatory=$true)][string]$Out,
      [Parameter(Mandatory=$true)][string]$Data)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$XNS = 'http://www.w3.org/XML/1998/namespace'
# Thu tu phan tu trong w:rPr theo luoc do OOXML (Word bao loi neu sai thu tu)
$THU_TU = @('rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','outline','shadow','emboss',
  'imprint','noProof','snapToGrid','vanish','webHidden','color','spacing','w','kern','position','sz','szCs',
  'highlight','u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath')

if ((Resolve-Path $In).Path -eq [IO.Path]::GetFullPath($Out)) { throw 'Out trung voi file goc - khong duoc sua file goc' }
Copy-Item -LiteralPath $In -Destination $Out -Force
$marks = Get-Content -Raw -Encoding UTF8 $Data | ConvertFrom-Json

$zip = [IO.Compression.ZipFile]::Open((Resolve-Path $Out).Path, 'Update')
try {
  $entry = $zip.GetEntry('word/document.xml')
  $sr = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
  $xml = New-Object Xml.XmlDocument; $xml.PreserveWhitespace = $true; $xml.LoadXml($sr.ReadToEnd()); $sr.Close()
  $ns = New-Object Xml.XmlNamespaceManager($xml.NameTable); $ns.AddNamespace('w', $WNS)

  function Get-RPr($r) {
    $p = $r.SelectSingleNode('w:rPr', $ns)
    if (-not $p) { $p = $xml.CreateElement('w', 'rPr', $WNS); [void]$r.PrependChild($p) }
    $p
  }
  function Set-Prop($rPr, [string]$name, [hashtable]$attrs) {
    foreach ($old in @($rPr.SelectNodes("w:$name", $ns))) { [void]$rPr.RemoveChild($old) }
    $el = $xml.CreateElement('w', $name, $WNS)
    foreach ($k in $attrs.Keys) { [void]$el.SetAttribute($k, $WNS, $attrs[$k]) }
    $idx = $THU_TU.IndexOf($name); $truoc = $null
    foreach ($c in $rPr.ChildNodes) {
      if ($c.NamespaceURI -eq $WNS -and $THU_TU.IndexOf($c.LocalName) -gt $idx) { $truoc = $c; break }
    }
    if ($truoc) { [void]$rPr.InsertBefore($el, $truoc) } else { [void]$rPr.AppendChild($el) }
  }
  function Format-Run($r, [string]$kieu) {
    $rPr = Get-RPr $r
    Set-Prop $rPr 'b' @{}; Set-Prop $rPr 'bCs' @{}
    if ($kieu -eq 'het_hieu_luc') {
      Set-Prop $rPr 'strike' @{}
      foreach ($h in @($rPr.SelectNodes('w:highlight', $ns))) { [void]$rPr.RemoveChild($h) }
      Set-Prop $rPr 'shd' @{ 'val' = 'clear'; 'color' = 'auto'; 'fill' = 'FF0000' }
    } elseif ($kieu -eq 'vang') {
      Set-Prop $rPr 'highlight' @{ 'val' = 'yellow' }
    } # 'dam' : chi in dam
  }
  function Set-Text($r, [string]$s) {
    foreach ($t in @($r.SelectNodes('w:t', $ns))) { [void]$r.RemoveChild($t) }
    $t = $xml.CreateElement('w', 't', $WNS); $t.InnerText = $s
    $sp = $xml.CreateAttribute('xml', 'space', $XNS); $sp.Value = 'preserve'   # tien to 'xml' bat buoc
    [void]$t.Attributes.Append($sp)
    [void]$r.AppendChild($t)
  }
  # Cac run chua chu cua doan p (bo run trong w:del, bo doan long trong khung chu)
  function Get-Runs($p) {
    $kq = @()
    foreach ($r in $p.SelectNodes('.//w:r[w:t and not(ancestor::w:del)]', $ns)) {
      if ($r.SelectSingleNode('ancestor::w:p[1]', $ns) -eq $p) { $kq += $r }
    }
    $kq
  }
  # Tach run r thanh [0,a) [a,b) [b,end) theo vi tri ky tu; tra ve run giua. Run co nhieu w:t / tab: lay nguyen run.
  function Split-Run($r, [int]$a, [int]$b) {
    $ts = @($r.SelectNodes('w:t', $ns)); $text = ($ts | ForEach-Object { $_.InnerText }) -join ''
    $khac = @($r.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -notin @('rPr', 't') })
    if ($ts.Count -ne 1 -or $khac.Count -gt 0) { return $r }
    $parent = $r.ParentNode
    if ($a -gt 0) { $l = $r.CloneNode($true); Set-Text $l $text.Substring(0, $a); [void]$parent.InsertBefore($l, $r) }
    if ($b -lt $text.Length) { $rr = $r.CloneNode($true); Set-Text $rr $text.Substring($b); [void]$parent.InsertAfter($rr, $r) }
    Set-Text $r $text.Substring($a, $b - $a)
    $r
  }

  # Bo qua doan muc luc (kieu TOC1, TOC2...) de khong danh dau nham dong muc luc
  $paras = @($xml.SelectNodes('//w:body//w:p', $ns) | Where-Object {
    $st = $_.SelectSingleNode('w:pPr/w:pStyle/@w:val', $ns); -not ($st -and $st.Value -match '^(TOC|toc|MucLuc)') })
  $dem = 0; $khong = @()
  foreach ($m in $marks) {
    $tim = [string]$m.tim; $tatca = ([string]$m.lan -eq 'tat_ca'); $can = 1
    if (-not $tatca -and $m.lan) { $can = [int]$m.lan }
    $gap = 0; $xong = $false
    foreach ($p in $paras) {
      if ($xong) { break }
      $tu = 0
      while ($true) {
        $runs = @(Get-Runs $p)
        $doan = @($runs | ForEach-Object { [string]((@($_.SelectNodes('w:t', $ns)) | ForEach-Object { $_.InnerText }) -join '') })
        $full = $doan -join ''
        $vt = $full.IndexOf($tim, $tu, [StringComparison]::Ordinal)
        if ($vt -lt 0) { break }
        $gap++
        $ket = $vt + $tim.Length; $tu = $ket
        if (-not $tatca -and $gap -ne $can) { continue }
        # tach + dinh dang cac run giao voi [vt, ket)
        $pos = 0; $giua = @()
        for ($i = 0; $i -lt $runs.Count; $i++) {
          $len = $doan[$i].Length; $s = $pos; $e = $pos + $len; $pos = $e
          if ($e -le $vt -or $s -ge $ket) { continue }
          $a = [Math]::Max(0, $vt - $s); $b = [Math]::Min($len, $ket - $s)
          $giua += (Split-Run $runs[$i] $a $b)
        }
        if ($giua.Count -eq 0) { continue }
        foreach ($r in $giua) { Format-Run $r ([string]$m.kieu) }
        if ($m.them) {
          $cuoi = $giua[-1]; $moi = $cuoi.CloneNode($true)
          Set-Text $moi (' ' + [string]$m.them)
          $rPr = Get-RPr $moi
          foreach ($x in @('strike', 'shd', 'highlight')) { foreach ($o in @($rPr.SelectNodes("w:$x", $ns))) { [void]$rPr.RemoveChild($o) } }
          Format-Run $moi $(if ($m.kieu -eq 'vang') { 'vang' } else { 'dam' })
          [void]$cuoi.ParentNode.InsertAfter($moi, $cuoi)
          $tu = $ket + 1 + ([string]$m.them).Length
        }
        $dem++
        if (-not $tatca) { $xong = $true; break }
      }
    }
    if ($gap -eq 0 -or (-not $tatca -and $gap -lt $can)) { $khong += $tim }
  }

  $entry.Delete()
  $ne = $zip.CreateEntry('word/document.xml')
  $sw = New-Object IO.StreamWriter($ne.Open(), (New-Object Text.UTF8Encoding($false)))
  $xml.Save($sw); $sw.Close()
} finally { $zip.Dispose() }

"Da danh dau: $dem vi tri / $($marks.Count) muc"
if ($khong.Count) { "KHONG THAY ($($khong.Count)):"; $khong | ForEach-Object { "  - $_" } }
