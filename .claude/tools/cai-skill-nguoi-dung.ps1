# Cai ban tro cua cac skill trong 05-CLAUDE len cap nguoi dung (~\.claude\skills) de goi duoc tu moi thu muc.
# Ban goc van nam trong .claude\skills cua tung thu muc; ban tro chi chi duong toi ban goc.
# Chay lai khi: them skill, doi dong description, hoac cai tren may khac.
# Cach dung: powershell -NoProfile -File ".claude\tools\cai-skill-nguoi-dung.ps1"
$ErrorActionPreference = 'Stop'
$goc = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\..\..'))
$dich = Join-Path $env:USERPROFILE '.claude\skills'
$dau = '<!-- ban-tro-tu-dong -->'
$boQua = @('doc-tieu-chuan')   # da co ban day du o cap nguoi dung
$enc = New-Object Text.UTF8Encoding($false)
foreach ($tm in '02-KCS ho so thiet ke', '04-Lap bang tinh', '06-Tro ly thiet ke', '09- RM Bridge') {
  $cs = Join-Path $goc $tm
  foreach ($d in Get-ChildItem (Join-Path $cs '.claude\skills') -Directory) {
    if ($boQua -contains $d.Name) { continue }
    $src = Join-Path $d.FullName 'SKILL.md'
    $m = [regex]::Match([IO.File]::ReadAllText($src), '(?m)^description:[^\r\n]*')
    if (-not $m.Success) { "BO QUA $($d.Name): khong co description"; continue }
    $out = Join-Path $dich "$($d.Name)\SKILL.md"
    if ((Test-Path $out) -and -not [IO.File]::ReadAllText($out).Contains($dau)) { "BO QUA $($d.Name): da co skill khac cung ten, khong ghi de"; continue }
    $cl = if (Test-Path (Join-Path $cs 'CLAUDE.md')) { "2. Đọc ``$cs\CLAUDE.md``.`n3. " } else { '2. ' }
    $nd = @"
---
name: $($d.Name)
$($m.Value)
---
$dau

# $($d.Name) (bản trỏ)

Bản gốc: ``$src``. Không sửa file này, sửa ở bản gốc.

1. Chuyển thư mục làm việc tới ``$cs``. Mọi đường dẫn tương đối trong skill (``.claude\...``, ``00-CHUNG\...``, ``01-DU AN\...``) tính từ đây.
${cl}Đọc toàn bộ ``$src`` rồi làm đúng theo đó. Skill khác được nhắc tới thì đọc trong ``$cs\.claude\skills``.
"@
    New-Item -ItemType Directory -Force (Split-Path $out) | Out-Null
    [IO.File]::WriteAllText($out, ($nd -replace "`r`n", "`n"), $enc); "OK $($d.Name)"
  }
}