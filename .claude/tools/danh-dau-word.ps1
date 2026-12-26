# Danh dau KCS truc tiep tren BAN SAO file Word (.docx) - khong sua file goc.
# Cach dung:
#   powershell -NoProfile -ExecutionPolicy Bypass -File ".claude\tools\danh-dau-word.ps1" -In "<goc.docx>" -Out "<ban sao KCS.docx>" -Data "<marks.json>"
# marks.json (UTF-8): mang cac muc
#   { "tim": "<doan van ban can danh dau>", "kieu": "vang" | "het_hieu_luc" | "lap_lai",
#     "them": "<chu chen them, in dam>" (tuy chon), "vi_tri": "sau" (mac dinh, cung dong) | "duoi" (dong moi ngay ben duoi), "lan": 1 | "tat_ca" (mac dinh 1 = lan xuat hien dau) }
#   kieu "vang"         : to nen vang + in dam (loi chinh ta, logic, sot du an khac, ky thuat, [CAN XAC MINH])
#   kieu "het_hieu_luc" : gach ngang + to nen do (van ban het hieu luc); "them" = van ban thay the (in dam)
#   kieu "lap_lai"      : gach ngang + nen vang (van ban / tieu chuan bi liet ke lap lai); giu lan dau, gach cac lan sau bang "lan".
#   "vi_tri": "duoi"    : moi dong cua "them" (cach nhau \n) thanh 1 doan moi ngay duoi doan goc, cung kieu doan (o bang: cung o).
#   "them" voi kieu "vang" cung in dam + nen vang (vd " [CẦN XÁC MINH]").
#   "ly_do": "<vi sao danh dau>" (BAT BUOC khi KCS thuyet minh, anh Tuannd chi dao 06/12/2026) -> ghi chu (comment)
#            Word gan dung doan danh dau; xuong dong bang \n.
# Track Changes: "them" duoc chen dang thay doi theo doi (w:ins, tac gia -TacGia); file bat san Track Changes
#   (settings trackRevisions) de nguoi thiet ke sua tiep cung duoc ghi lai. Tat bang -KhongTheoDoi.
# Tim trong moi doan van (ke ca trong bang), noi cac run lai de tim, tach run tai bien doan tim.
# Ket qua: in so muc tim thay / KHONG THAY de nguoi dung sua chuoi "tim".
param([Parameter(Mandatory=$true)][string]$In, [Parameter(Mandatory=$true)][string]$Out,
      [Parameter(Mandatory=$true)][string]$Data, [string]$TacGia = 'KCS - Claude', [string]$VietTat = 'KCS',
      [switch]$KhongTheoDoi)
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

$NGAY = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
$zip = [IO.Compression.ZipFile]::Open((Resolve-Path $Out).Path, 'Update')
try {
  function Read-Part([string]$ten) {
    $e = $zip.GetEntry($ten); if (-not $e) { return $null }
    $r = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
    $d = New-Object Xml.XmlDocument; $d.PreserveWhitespace = $true; $d.LoadXml($r.ReadToEnd()); $r.Close(); $d
  }
  function Write-Part([string]$ten, $doc) {
    $e = $zip.GetEntry($ten); if ($e) { $e.Delete() }
    $n = $zip.CreateEntry($ten)
    $w = New-Object IO.StreamWriter($n.Open(), (New-Object Text.UTF8Encoding($false)))
    $doc.Save($w); $w.Close()
  }
  $xml = Read-Part 'word/document.xml'
  $ns = New-Object Xml.XmlNamespaceManager($xml.NameTable); $ns.AddNamespace('w', $WNS)
  # so id cho ghi chu / thay doi: lon hon moi w:id dang co
  $ID = 1000
  foreach ($a in $xml.SelectNodes('//@w:id', $ns)) { $v = 0; if ([int]::TryParse($a.Value, [ref]$v) -and $v -ge $ID) { $ID = $v + 1 } }
  # phan ghi chu (comments.xml): nap neu co, tao moi neu chua
  $cm = Read-Part 'word/comments.xml'
  if (-not $cm) { $cm = New-Object Xml.XmlDocument; $cm.LoadXml("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:comments xmlns:w=`"$WNS`"/>") }
  foreach ($a in $cm.SelectNodes('//@*[local-name()="id"]')) { $v = 0; if ([int]::TryParse($a.Value, [ref]$v) -and $v -ge $ID) { $ID = $v + 1 } }
  $soGhiChu = 0
  function Add-Comment([string]$noiDung) {
    $c = $cm.CreateElement('w', 'comment', $WNS)
    foreach ($kv in @(@('id', [string]$script:ID), @('author', $TacGia), @('date', $NGAY), @('initials', $VietTat))) {
      [void]$c.SetAttribute($kv[0], $WNS, $kv[1]) }
    foreach ($dong in ($noiDung -split "`n")) {
      $p = $cm.CreateElement('w', 'p', $WNS); $r = $cm.CreateElement('w', 'r', $WNS); $t = $cm.CreateElement('w', 't', $WNS)
      $t.InnerText = $dong; $sp = $cm.CreateAttribute('xml', 'space', $XNS); $sp.Value = 'preserve'; [void]$t.Attributes.Append($sp)
      [void]$r.AppendChild($t); [void]$p.AppendChild($r); [void]$c.AppendChild($p)
    }
    [void]$cm.DocumentElement.AppendChild($c)
    $script:soGhiChu++; $script:ID++; $script:ID - 1
  }
  function New-W([string]$ten, [string]$id) {
    $el = $xml.CreateElement('w', $ten, $WNS); if ($id) { [void]$el.SetAttribute('id', $WNS, $id) }; $el
  }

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
    } elseif ($kieu -eq 'lap_lai') {
      Set-Prop $rPr 'strike' @{}
      Set-Prop $rPr 'highlight' @{ 'val' = 'yellow' }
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
  # Danh dau dau doan (paragraph mark) cua p la duoc chen (Track Changes)
  function Set-InsMark($p) {
    $pPr = $p.SelectSingleNode('w:pPr', $ns)
    if (-not $pPr) { $pPr = New-W 'pPr'; [void]$p.PrependChild($pPr) }
    $rp = $pPr.SelectSingleNode('w:rPr', $ns)
    if (-not $rp) {
      $rp = New-W 'rPr'; $truoc = $pPr.SelectSingleNode('w:sectPr | w:pPrChange', $ns)
      if ($truoc) { [void]$pPr.InsertBefore($rp, $truoc) } else { [void]$pPr.AppendChild($rp) }
    }
    if ($rp.SelectSingleNode('w:ins', $ns)) { return }
    $i = New-W 'ins' ([string]$script:ID); $script:ID++
    [void]$i.SetAttribute('author', $WNS, $TacGia); [void]$i.SetAttribute('date', $WNS, $NGAY)
    [void]$rp.PrependChild($i)
  }
  # Chen cac dong thanh doan moi ngay duoi doan p (sau cac doan KCS da chen truoc do cho p), dinh dang theo run mau
  $doanMoi = New-Object System.Collections.ArrayList
  function Add-Below($p, $mau, [string]$noiDung, [string]$kieu) {
    $neo = $p
    while ($true) {
      $n = $neo.SelectSingleNode('following-sibling::*[1]', $ns)
      if ($n -and $doanMoi.Contains($n)) { $neo = $n } else { break }
    }
    foreach ($dong in ($noiDung -split "`r?`n")) {
      $q = New-W 'p'
      $pPr = $p.SelectSingleNode('w:pPr', $ns)
      if ($pPr) {
        $c = $pPr.CloneNode($true)
        foreach ($x in @($c.SelectNodes('w:sectPr | w:pPrChange | w:rPr/w:ins | w:rPr/w:del | w:rPr/w:rPrChange', $ns))) { [void]$x.ParentNode.RemoveChild($x) }
        [void]$q.AppendChild($c)
      }
      $r = New-W 'r'; [void]$r.AppendChild((Get-RPr $mau).CloneNode($true)); $rPr = Get-RPr $r
      foreach ($x in @($rPr.SelectNodes('w:strike | w:shd | w:highlight | w:rPrChange', $ns))) { [void]$rPr.RemoveChild($x) }
      Format-Run $r $(if ($kieu -eq 'vang') { 'vang' } else { 'dam' })
      Set-Text $r $dong
      if ($KhongTheoDoi) { [void]$q.AppendChild($r) }
      else {
        $i = New-W 'ins' ([string]$script:ID); $script:ID++
        [void]$i.SetAttribute('author', $WNS, $TacGia); [void]$i.SetAttribute('date', $WNS, $NGAY)
        [void]$i.AppendChild($r); [void]$q.AppendChild($i)
        # Reject phai tra lai dung ban goc: doan sau la w:p thi danh dau doan moi, khong (cuoi o bang) thi danh dau doan neo
        $ke = $neo.SelectSingleNode('following-sibling::*[1]', $ns)
        if ($ke -and $ke.LocalName -eq 'p') { Set-InsMark $q } else { Set-InsMark $neo }
      }
      [void]$neo.ParentNode.InsertAfter($q, $neo); [void]$doanMoi.Add($q); $neo = $q
    }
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
        $diemCuoi = $giua[-1]          # phan tu cuoi cua vung danh dau (de gan ghi chu)
        if ($m.them -and [string]$m.vi_tri -eq 'duoi') {
          Add-Below $p $giua[0] ([string]$m.them) ([string]$m.kieu)
        } elseif ($m.them) {
          $cuoi = $giua[-1]; $moi = $cuoi.CloneNode($true)
          Set-Text $moi (' ' + [string]$m.them)
          $rPr = Get-RPr $moi
          foreach ($x in @('strike', 'shd', 'highlight')) { foreach ($o in @($rPr.SelectNodes("w:$x", $ns))) { [void]$rPr.RemoveChild($o) } }
          Format-Run $moi $(if ($m.kieu -eq 'vang') { 'vang' } else { 'dam' })
          if ($KhongTheoDoi) {
            [void]$cuoi.ParentNode.InsertAfter($moi, $cuoi); $diemCuoi = $moi
          } else {
            # chen dang Track Changes (Insert) cua tac gia KCS
            $ins = New-W 'ins' ([string]$ID); $ID++
            [void]$ins.SetAttribute('author', $WNS, $TacGia); [void]$ins.SetAttribute('date', $WNS, $NGAY)
            [void]$ins.AppendChild($moi); [void]$cuoi.ParentNode.InsertAfter($ins, $cuoi); $diemCuoi = $ins
          }
          $tu = $ket + 1 + ([string]$m.them).Length
        }
        if ($m.ly_do) {
          # ghi chu Word: commentRangeStart truoc doan, commentRangeEnd + commentReference sau doan
          $cid = [string](Add-Comment ([string]$m.ly_do))
          [void]$giua[0].ParentNode.InsertBefore((New-W 'commentRangeStart' $cid), $giua[0])
          $end = New-W 'commentRangeEnd' $cid
          [void]$diemCuoi.ParentNode.InsertAfter($end, $diemCuoi)
          $ref = $xml.CreateElement('w', 'r', $WNS); [void]$ref.AppendChild((New-W 'commentReference' $cid))
          [void]$end.ParentNode.InsertAfter($ref, $end)
        }
        $dem++
        if (-not $tatca) { $xong = $true; break }
      }
    }
    if ($gap -eq 0 -or (-not $tatca -and $gap -lt $can)) { $khong += $tim }
  }

  Write-Part 'word/document.xml' $xml
  if ($soGhiChu -gt 0) {
    Write-Part 'word/comments.xml' $cm
    # quan he document -> comments va kieu noi dung (neu file goc chua co ghi chu)
    $rels = Read-Part 'word/_rels/document.xml.rels'; $RNS = $rels.DocumentElement.NamespaceURI
    $coRel = $false; $ids = @()
    foreach ($rl in $rels.DocumentElement.ChildNodes) {
      if ($rl.NodeType -ne 'Element') { continue }
      $ids += $rl.GetAttribute('Id'); if ($rl.GetAttribute('Type') -like '*/comments') { $coRel = $true }
    }
    if (-not $coRel) {
      $n = 1; while ($ids -contains "rIdKCS$n") { $n++ }
      $rl = $rels.CreateElement('Relationship', $RNS); $rl.SetAttribute('Id', "rIdKCS$n")
      $rl.SetAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments')
      $rl.SetAttribute('Target', 'comments.xml'); [void]$rels.DocumentElement.AppendChild($rl)
      Write-Part 'word/_rels/document.xml.rels' $rels
    }
    $ct = Read-Part '[Content_Types].xml'; $CNS = $ct.DocumentElement.NamespaceURI; $coCt = $false
    foreach ($o in $ct.DocumentElement.ChildNodes) { if ($o.NodeType -eq 'Element' -and $o.GetAttribute('PartName') -eq '/word/comments.xml') { $coCt = $true } }
    if (-not $coCt) {
      $o = $ct.CreateElement('Override', $CNS); $o.SetAttribute('PartName', '/word/comments.xml')
      $o.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml')
      [void]$ct.DocumentElement.AppendChild($o); Write-Part '[Content_Types].xml' $ct
    }
  }
  if (-not $KhongTheoDoi) {
    # bat Track Changes: w:trackRevisions dat dung thu tu trong w:settings (sau revisionView, truoc doNotTrackMoves...)
    $st = Read-Part 'word/settings.xml'
    if ($st) {
      $sns = New-Object Xml.XmlNamespaceManager($st.NameTable); $sns.AddNamespace('w', $WNS)
      if (-not $st.SelectSingleNode('/w:settings/w:trackRevisions', $sns)) {
        $TRUOC = @('writeProtection','view','zoom','removePersonalInformation','removeDateAndTime','doNotDisplayPageBoundaries',
          'displayBackgroundShape','printPostScriptOverText','printFractionalCharacterWidth','printFormsData','embedTrueTypeFonts',
          'embedSystemFonts','saveSubsetFonts','saveFormsData','mirrorMargins','alignBordersAndEdges','bordersDoNotSurroundHeader',
          'bordersDoNotSurroundFooter','gutterAtTop','hideSpellingErrors','hideGrammaticalErrors','activeWritingStyle','proofState',
          'formsDesign','attachedTemplate','linkStyles','stylePaneFormatFilter','stylePaneSortMethod','documentType','mailMerge','revisionView')
        $tr = $st.CreateElement('w', 'trackRevisions', $WNS); $sau = $null
        foreach ($c in $st.DocumentElement.ChildNodes) {
          if ($c.NodeType -eq 'Element' -and -not ($c.NamespaceURI -eq $WNS -and $TRUOC -contains $c.LocalName)) { $sau = $c; break }
        }
        if ($sau) { [void]$st.DocumentElement.InsertBefore($tr, $sau) } else { [void]$st.DocumentElement.AppendChild($tr) }
        Write-Part 'word/settings.xml' $st
      }
    }
  }
} finally { $zip.Dispose() }

"Da danh dau: $dem vi tri / $($marks.Count) muc; ghi chu (comment): $soGhiChu; Track Changes: $(if ($KhongTheoDoi) { 'tat' } else { 'bat' })"
if ($khong.Count) { "KHONG THAY ($($khong.Count)):"; $khong | ForEach-Object { "  - $_" } }
