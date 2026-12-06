# Chuyen van ban Markdown (tieu de #, bullet, checklist - [ ], bang |, **dam**) sang Word (.docx, A4 dung).
# Cach dung: powershell -NoProfile -File ".claude\tools\md-sang-word.ps1" -In "<file.md>" -Out "<file.docx>"
param([string]$In, [string]$Out)
# Convert a simple Markdown subset to .docx (headings, paragraphs, bullets, checkboxes, tables, code, **bold**)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
function Esc([string]$s) { [System.Security.SecurityElement]::Escape($s) }
function Runs([string]$text, [bool]$bold = $false) {
  $text = $text -replace '`', ''
  $parts = [regex]::Split($text, '(\*\*[^*]+\*\*)')
  $sb = ''
  foreach ($p in $parts) {
    if ($p -eq '') { continue }
    $b = $bold
    if ($p -match '^\*\*(.+)\*\*$') { $p = $Matches[1]; $b = $true }
    $rpr = if ($b) { '<w:rPr><w:b/></w:rPr>' } else { '' }
    $sb += "<w:r>$rpr<w:t xml:space=`"preserve`">$(Esc $p)</w:t></w:r>"
  }
  $sb
}
function Para([string]$text, [string]$style = '', [string]$extraPPr = '') {
  $ppr = ''
  if ($style -or $extraPPr) { $ppr = '<w:pPr>' + $(if ($style) { "<w:pStyle w:val=`"$style`"/>" }) + $extraPPr + '</w:pPr>' }
  "<w:p>$ppr$(Runs $text)</w:p>"
}
$box = [string][char]0x2610
$lines = Get-Content -Raw -Encoding UTF8 $In -ErrorAction Stop
$lines = $lines -split "`r?`n"
$body = New-Object System.Text.StringBuilder
$i = 0; $inCode = $false
while ($i -lt $lines.Count) {
  $l = $lines[$i]
  if ($l -match '^```') { $inCode = -not $inCode; $i++; continue }
  if ($inCode) { [void]$body.Append((Para $l 'Code')); $i++; continue }
  if ($l -match '^\s*\|') {
    $rows = @()
    while ($i -lt $lines.Count -and $lines[$i] -match '^\s*\|') {
      $r = $lines[$i].Trim().Trim('|')
      if ($r -notmatch '^[\s\-:|]+$' -or $r -notmatch '-') { $rows += ,($r -split '\|' | ForEach-Object { $_.Trim() }) }
      $i++
    }
    $n = ($rows | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum
    $tbl = '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid>' + ('<w:gridCol/>' * $n) + '</w:tblGrid>'
    for ($ri = 0; $ri -lt $rows.Count; $ri++) {
      $tbl += '<w:tr>' + $(if ($ri -eq 0) { '<w:trPr><w:tblHeader/></w:trPr>' })
      for ($ci = 0; $ci -lt $n; $ci++) {
        $cell = if ($ci -lt $rows[$ri].Count) { $rows[$ri][$ci] } else { '' }
        $shd = if ($ri -eq 0) { '<w:shd w:val="clear" w:color="auto" w:fill="C6D9EB"/>' } else { '' }
        $tbl += "<w:tc><w:tcPr>$shd</w:tcPr><w:p><w:pPr><w:spacing w:before=`"40`" w:after=`"40`"/></w:pPr>$(Runs $cell ($ri -eq 0))</w:p></w:tc>"
      }
      $tbl += '</w:tr>'
    }
    $tbl += '</w:tbl><w:p/>'
    [void]$body.Append($tbl); continue
  }
  if ($l -match '^(#{1,3})\s+(.*)$') { [void]$body.Append((Para $Matches[2] ("Heading" + $Matches[1].Length))) }
  elseif ($l -match '^>\s?(.*)$') { [void]$body.Append((Para $Matches[1] 'Note')) }
  elseif ($l -match '^(\s*)- \[ \]\s+(.*)$') { $lv = [math]::Floor($Matches[1].Length / 2); $ex = if ($lv -gt 0) { "<w:ind w:left=`"$(567 + 425*$lv)`" w:hanging=`"340`"/>" } else { '' }; [void]$body.Append((Para ("$box  " + $Matches[2]) 'Checklist' $ex)) }
  elseif ($l -match '^(\s*)[-*]\s+(.*)$') {
    $lvl = [math]::Floor($Matches[1].Length / 2)
    [void]$body.Append((Para ([string][char]0x2022 + "  " + $Matches[2]) 'Bullet' "<w:ind w:left=`"$(360 + 360*$lvl)`" w:hanging=`"260`"/>"))
  }
  elseif ($l.Trim() -eq '') { }
  else { [void]$body.Append((Para $l)) }
  $i++
}
$doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + $body.ToString() + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1418" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>'
$styles = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:sz w:val="26"/><w:szCs w:val="26"/><w:lang w:val="vi-VN"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="60" w:after="60" w:line="276" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:jc w:val="left"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="60"/><w:jc w:val="left"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:i/><w:sz w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Note"><w:name w:val="Ghi chu"/><w:basedOn w:val="Normal"/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="6" w:color="2E75B6"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="EAF1FB"/><w:ind w:left="200"/></w:pPr><w:rPr><w:i/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Checklist"><w:name w:val="Checklist"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="567" w:hanging="340"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Bullet"><w:name w:val="Bullet"/><w:basedOn w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="left"/><w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/></w:pPr><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="20"/></w:rPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:left w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:right w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="808080"/></w:tblBorders><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:pPr><w:jc w:val="left"/></w:pPr></w:style>
</w:styles>
'@
$ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
$rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
$drels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
if (Test-Path $Out) { Remove-Item $Out -Force }
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null
$zip = [System.IO.Compression.ZipFile]::Open($Out, 'Create')
$enc = New-Object System.Text.UTF8Encoding($false)
foreach ($e in @(@('[Content_Types].xml',$ct),@('_rels/.rels',$rels),@('word/document.xml',$doc),@('word/_rels/document.xml.rels',$drels),@('word/styles.xml',$styles.Trim()))) {
  $w = New-Object System.IO.StreamWriter($zip.CreateEntry($e[0]).Open(), $enc); $w.Write($e[1]); $w.Close()
}
$zip.Dispose()
"OK $Out"
