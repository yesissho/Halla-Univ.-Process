param([string]$InputPath = '', [string]$ColumnsText = '')

# 가명처리 도구: 엑셀에서 고른 열의 값을 name1, jumin1 같은 코드로 바꾸고 매핑표를 따로 만든다.
# Windows 기본 기능만 쓰며, 아무것도 밖으로 보내지 않는다.

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
. (Join-Path $PSScriptRoot 'xlsx_reader.ps1')
. (Join-Path $PSScriptRoot 'xlsx_writer.ps1')

function Get-CleanPath {
    param([string]$Text)
    return $Text.Trim().Trim('"').Trim("'").Trim()
}

# 같은 값인지 비교할 때 쓰는 열쇠: 공백·하이픈·점을 빼고 비교한다. (810106-1560113 = 8101061560113)
function Get-ValueKey {
    param([string]$Value)
    return ($Value -replace '[\s\-‐‑–—\.]', '')
}

# 열 이름에 맞는 기본 접두어
$defaultPrefix = [ordered]@{
    '이름' = 'name'; '성명' = 'name'; '예금주' = 'name'
    '주민등록번호' = 'jumin'; '주민번호' = 'jumin'
    '계좌번호' = 'acct'; '은행' = 'bank'
    '전화번호' = 'phone'; '연락처' = 'phone'; '휴대폰' = 'phone'; '주소' = 'addr'; '이메일' = 'email'
}

Write-Host '=== 가명처리 도구 (고른 열의 값을 코드로 바꾸기) ==='
Write-Host ''

# ---------- 1. 엑셀 파일 ----------
if ($InputPath -eq '') { $InputPath = Read-Host '가명처리할 엑셀(xlsx) 파일 경로를 붙여넣고 Enter' }
$InputPath = Get-CleanPath $InputPath
if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) { Write-Host "파일을 찾지 못했습니다: $InputPath"; exit 1 }
if ([System.IO.Path]::GetExtension($InputPath).ToLower() -ne '.xlsx') { Write-Host 'xlsx 파일만 처리합니다. (엑셀에서 다른 이름으로 저장 > Excel 통합 문서)'; exit 1 }

try { $sheets = Read-Xlsx -Path $InputPath }
catch {
    Write-Host "엑셀 파일을 읽지 못했습니다: $($_.Exception.Message)"
    Write-Host '엑셀에서 열려 있으면 닫고, 암호가 걸려 있으면 풀고 다시 실행하세요.'
    exit 1
}
if ($sheets.Count -eq 0) { Write-Host '읽을 수 있는 시트가 없습니다.'; exit 1 }

# 첫 줄을 열 이름으로 본다. 비어 있거나 겹치는 열 이름은 구분되게 바꾼다.
foreach ($sh in $sheets) {
    $seen = @{}
    for ($i = 0; $i -lt $sh.Headers.Count; $i++) {
        $h = ([string]$sh.Headers[$i]).Trim()
        if ($h -eq '') { $h = '열' + ($i + 1) }
        $base = $h; $n = 2
        while ($seen.ContainsKey($h)) { $h = "$base($n)"; $n++ }
        $seen[$h] = $true
        $sh.Headers[$i] = $h
    }
}

Write-Host ''
Write-Host '이 파일의 열 이름:'
foreach ($sh in $sheets) { Write-Host ("  [{0}] {1}" -f $sh.Name, ($sh.Headers -join ' | ')) }
Write-Host ''

# ---------- 2. 바꿀 열 ----------
Write-Host '바꿀 열 이름을 쉼표로 구분해 입력하세요.  예: 이름, 주민등록번호, 계좌번호'
Write-Host '접두어를 직접 정하려면 열이름=접두어 로 적습니다.  예: 이름=name, 연락처=tel'
if ($ColumnsText -eq '') { $ColumnsText = Read-Host '열 이름' }

$targets = New-Object System.Collections.Generic.List[object]
$colNo = 0
foreach ($part in ($ColumnsText -split '[,，]')) {
    $p = $part.Trim()
    if ($p -eq '') { continue }
    $col = $p; $prefix = ''
    if ($p -match '^(.+?)\s*=\s*([A-Za-z][A-Za-z0-9_]*)$') { $col = $Matches[1].Trim(); $prefix = $Matches[2] }
    if ($prefix -eq '') {
        if ($defaultPrefix.Contains($col)) { $prefix = $defaultPrefix[$col] }
        else { $colNo++; $prefix = "col$colNo" }
    }
    if (@($targets | Where-Object { $_.Column -eq $col }).Count -gt 0) { continue }
    $targets.Add([pscustomobject]@{ Column = $col; Prefix = $prefix })
}
if ($targets.Count -eq 0) { Write-Host '열 이름을 입력하지 않았습니다.'; exit 1 }

# 입력한 열이 어느 시트에도 없으면 멈춘다 (오타 방지)
$missing = @()
foreach ($t in $targets) {
    $found = $false
    foreach ($sh in $sheets) { if ($sh.Headers -contains $t.Column) { $found = $true } }
    if (-not $found) { $missing += $t.Column }
}
if ($missing.Count -gt 0) {
    Write-Host ''
    Write-Host ('이 파일에 없는 열 이름입니다: ' + ($missing -join ', '))
    Write-Host '위에 보이는 열 이름과 글자·띄어쓰기를 똑같이 적어 다시 실행하세요. 아무것도 바꾸지 않았습니다.'
    exit 1
}

Write-Host ''
foreach ($t in $targets) { Write-Host ("  {0}  ->  {1}1, {1}2, ..." -f $t.Column, $t.Prefix) }

# ---------- 3. 코드 붙이고 바꾸기 ----------
# 같은 접두어끼리 번호를 이어 매긴다. (성명·예금주 열을 둘 다 name으로 하면 같은 사람은 같은 코드)
$codeByKey = @{}          # "접두어|열쇠" -> 코드
$counter = @{}            # 접두어 -> 마지막 번호
$mapRows = New-Object System.Collections.Generic.List[object]
$mapByCode = @{}
$variants = @{}         # 코드 -> 띄어쓰기·하이픈만 다른 표기 목록
$changed = 0

foreach ($sh in $sheets) {
    foreach ($t in $targets) {
        $ci = [Array]::IndexOf($sh.Headers, $t.Column)
        if ($ci -lt 0) { continue }
        $rowNo = 1
        foreach ($row in $sh.Rows) {
            $rowNo++
            if ($ci -ge $row.Count) { continue }
            $orig = [string]$row[$ci]
            if ($orig.Trim() -eq '') { continue }
            $key = Get-ValueKey $orig.Trim()
            if ($key -eq '') { continue }
            $mk = $t.Prefix + '|' + $key
            if (-not $codeByKey.ContainsKey($mk)) {
                if (-not $counter.ContainsKey($t.Prefix)) { $counter[$t.Prefix] = 0 }
                $counter[$t.Prefix]++
                $code = $t.Prefix + $counter[$t.Prefix]
                $codeByKey[$mk] = $code
                $m = [pscustomobject]@{
                    '코드' = $code; '원본값' = $orig.Trim(); '다른 표기' = ''; '열 이름' = $t.Column
                    '출현 횟수' = 0; '처음 나온 곳' = ('{0} 시트 {1}행' -f $sh.Name, $rowNo)
                }
                $mapRows.Add($m)
                $mapByCode[$code] = $m
            }
            $code = $codeByKey[$mk]
            $m = $mapByCode[$code]
            $m.'출현 횟수' = [int]$m.'출현 횟수' + 1
            $o = $orig.Trim()
            if (-not $variants.ContainsKey($code)) { $variants[$code] = New-Object System.Collections.Generic.List[string] }
            if ($o -ne $m.'원본값' -and -not $variants[$code].Contains($o)) {
                $variants[$code].Add($o)
                $m.'다른 표기' = ($variants[$code] -join ' / ')
            }
            if ($m.'열 이름' -notmatch ('(^|, )' + [regex]::Escape($t.Column) + '($|, )')) { $m.'열 이름' += ', ' + $t.Column }
            $row[$ci] = $code
            $changed++
        }
    }
}

# 출현 횟수는 글자로 저장되므로 문자열로 맞춘다
foreach ($m in $mapRows) { $m.'출현 횟수' = [string]$m.'출현 횟수' }

# ---------- 4. 저장 ----------
$dir = Split-Path -Parent $InputPath
$baseName = [System.IO.Path]::GetFileNameWithoutExtension($InputPath)
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$outPath = Join-Path $dir ("가명처리_{0}_{1}.xlsx" -f $baseName, $stamp)
$mapPath = Join-Path $dir ("매핑표_{0}_{1}.xlsx" -f $baseName, $stamp)

$outSheets = @()
foreach ($sh in $sheets) {
    $objs = New-Object System.Collections.Generic.List[object]
    foreach ($row in $sh.Rows) {
        $h = @{}
        for ($i = 0; $i -lt $sh.Headers.Count; $i++) { if ($i -lt $row.Count) { $h[$sh.Headers[$i]] = $row[$i] } }
        $objs.Add($h)
    }
    $widths = @(); foreach ($x in $sh.Headers) { $widths += 20 }
    $outSheets += @{ Name = $sh.Name; Headers = [string[]]$sh.Headers; Rows = $objs; Widths = $widths; Wrap = @() }
}

$mapHeaders = @('코드', '원본값', '다른 표기', '열 이름', '출현 횟수', '처음 나온 곳')
try {
    Write-Xlsx -Path $outPath -Sheets $outSheets
    Write-Xlsx -Path $mapPath -Sheets @(
        @{ Name = '매핑표'; Headers = $mapHeaders; Rows = $mapRows; Widths = @(12, 24, 30, 20, 10, 24); Wrap = @('다른 표기') }
    )
} catch {
    Write-Host "저장하지 못했습니다: $($_.Exception.Message)"
    exit 1
}

Write-Host ''
Write-Host ("완료: 값 {0}칸을 바꿨고, 서로 다른 값 {1}개에 코드를 붙였습니다." -f $changed, $mapRows.Count)
foreach ($t in $targets) {
    $n = 0; if ($counter.ContainsKey($t.Prefix)) { $n = $counter[$t.Prefix] }
    Write-Host ("  {0} ({1}): {2}개" -f $t.Column, $t.Prefix, $n)
}
Write-Host ''
Write-Host "가명처리 파일: $outPath"
Write-Host "매핑표:       $mapPath"
Write-Host ''
Write-Host '주의'
Write-Host ' - 고른 열만 바꿨습니다. 다른 열(소스 파일명, 주변 글자 등)에 남은 이름·번호는 직접 지우거나 고치세요.'
Write-Host ' - 매핑표는 원래 값으로 되돌리는 열쇠입니다. 가명처리 파일과 따로 보관하고 밖으로 보내지 마세요.'
Write-Host ' - 수식·서식·병합은 유지하지 않고 값만 글자로 저장합니다.'
