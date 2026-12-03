# 추출 규칙: 읽은 글자에서 주민등록번호·계좌번호·사업자등록번호와 그 주인 이름(상호)을 찾는다.
# 이 파일은 글자만 다루며 네트워크를 쓰지 않는다.

$script:BankPatterns = @(
    @('국민은행|국민|KOOKMIN|KBSTAR|KBBANK|(?<![A-Za-z0-9])KB(?![A-Za-z])', '국민은행'),
    @('신한은행|신한|SHINHAN', '신한은행'),
    @('우리은행|WOORI', '우리은행'),
    @('하나은행|KEB하나|(?<![A-Za-z0-9])HANA(?![A-Za-z])|(?<![A-Za-z0-9])KEB(?![A-Za-z])', '하나은행'),
    @('농협|NONGHYUP|NHBANK|(?<![A-Za-z0-9])NH(?![A-Za-z])', '농협'),
    @('기업은행|(?<![A-Za-z0-9])IBK(?![A-Za-z])', '기업은행'),
    @('제주은행|JEJUBANK', '제주은행'),
    @('카카오뱅크|KAKAOBANK', '카카오뱅크'),
    @('케이뱅크|(?<![A-Za-z0-9])KBANK(?![A-Za-z])', '케이뱅크'),
    @('토스뱅크|TOSSBANK', '토스뱅크'),
    @('새마을금고|(?<![A-Za-z0-9])MG(?![A-Za-z])', '새마을금고'),
    @('신협', '신협'),
    @('우체국', '우체국'),
    @('수협|SUHYUP', '수협'),
    @('제일은행|SC제일', 'SC제일은행'),
    @('씨티은행|CITIBANK', '씨티은행'),
    @('산업은행|(?<![A-Za-z0-9])KDB(?![A-Za-z])', '산업은행'),
    @('부산은행|(?<![A-Za-z0-9])BNK부산', '부산은행'),
    @('경남은행|(?<![A-Za-z0-9])BNK경남', '경남은행'),
    @('대구은행|iM뱅크|(?<![A-Za-z0-9])DGB(?![A-Za-z])', 'iM뱅크(대구은행)'),
    @('광주은행', '광주은행'),
    @('전북은행', '전북은행'),
    @('저축은행', '저축은행')
)
$script:AcctKeyword = '계좌|구좌|예금주|입금|은행|뱅크|농협|신협|새마을금고|우체국|수협|국민|신한|KOOKMIN|KBSTAR|(?<![A-Za-z0-9])(KB|NH|IBK|MG)(?![A-Za-z])'
$script:NameLabel = '성명|이름|성함|예금주명|예금주|수령인|신청인|고객명|대표자|강사명|참여자|참석자|대상자'
# 이름이 아닌 낱말에 들어가는 글자들
$script:NotName = '은행|뱅크|농협|신협|금고|우체국|수협|통장|사본|계좌|번호|예금|보통|저축|입출금|자유|종합|신분|주민|등록|면허|발급|주소|고객|성명|이름|금액|합계|지급|대한|민국|제주|서귀포|서울|특별|자치|본점|지점|영업|확인|거래|내역|일자|연락|전화|휴대|생년|월일|구분|비고|소속|직위|학과|교수|강사|학생|담당|부서|직원|수당|회의|자문|산학|협력|대학|사업|청장|시장|경찰|운전|자동차|귀하|내용|기간|장소|목적|용도|계약|품의|결재|첨부|이하|이상|원정|일금|세액|공제|실지급|소득|기타|사례|참석|위원|단장|센터|관리|행정|전담|인건비|여비|출장|국내|국외|개인|법인|정보|동의|수집|이용|제공|서명|날인|명부|명단|서류|문서|파일|양식|구형|신청|스캔|증빙|자료|결과|최종|수정|복사'
$script:Surnames = '김이박최정강조윤장임한오서신권황안송류유전홍고문양손배백허남심노하곽성차주우구민나진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예경봉사부가복태목형피두감호음빈동온'

# 글자 정리. ocr: 사진에서 읽은 글자라 공백을 모두 없앤다.
#           doc: 문서라 칸 구분(공백·탭)은 남기고 하이픈 주변 공백만 없앤다.
function Get-CleanLines {
    param([string[]]$Lines, [string]$Mode = 'ocr')
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($l in $Lines) {
        if ([string]::IsNullOrEmpty($l)) { continue }
        $c = $l -replace '[‐‑‒–—―ㅡ一~－]', '-'
        if ($Mode -eq 'ocr') { $c = $c -replace '\s', '' }
        else { $c = ($c -replace '[  ]*-[  ]*', '-').Trim(' ', "`r", "`n") }
        if ($c.Trim().Length -gt 0) { $out.Add($c) }
    }
    return ,$out.ToArray()
}

function Test-RrnChecksum {
    param([string]$Digits)
    if ($Digits.Length -ne 13) { return $false }
    $w = 2, 3, 4, 5, 6, 7, 8, 9, 2, 3, 4, 5
    $sum = 0
    for ($i = 0; $i -lt 12; $i++) { $sum += ([int][string]$Digits[$i]) * $w[$i] }
    return (((11 - ($sum % 11)) % 10) -eq [int][string]$Digits[12])
}

function Get-LineBank {
    param([string]$Text)
    foreach ($p in $script:BankPatterns) { if ($Text -match $p[0]) { return $p[1] } }
    return ''
}

# 돌려주는 값: @(은행, 출처)  출처 = line(같은 줄) | near(앞뒤 줄) | file(파일 안 다른 곳) | ''
function Get-HitBank {
    param([string[]]$Clean, [int]$I, [int]$Index, [string]$Mode)
    $best = ''; $bestDist = [int]::MaxValue
    foreach ($p in $script:BankPatterns) {
        foreach ($m in [regex]::Matches($Clean[$I], $p[0], [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)) {
            $dist = [Math]::Abs($m.Index - $Index)
            if ($dist -lt $bestDist) { $bestDist = $dist; $best = $p[1] }
        }
    }
    if ($best -ne '') { return @($best, 'line') }
    foreach ($d in 1..3) {
        foreach ($j in @(($I - $d), ($I + $d))) {
            if ($j -ge 0 -and $j -lt $Clean.Count) {
                $b = Get-LineBank $Clean[$j]
                if ($b -ne '') { return @($b, 'near') }
            }
        }
    }
    if ($Mode -eq 'ocr') {
        $b = Get-LineBank ($Clean -join "`n")
        if ($b -ne '') { return @($b, 'file') }
    }
    return @('', '')
}

function Get-Snippet {
    param([string]$Line, [int]$Index, [int]$Length)
    $from = [Math]::Max(0, $Index - 40)
    $to = [Math]::Min($Line.Length, $Index + $Length + 40)
    $s = $Line.Substring($from, $to - $from) -replace '\s+', ' '
    if ($from -gt 0) { $s = '…' + $s }
    if ($to -lt $Line.Length) { $s = $s + '…' }
    return $s
}

# ---------- 이름 찾기 ----------
function Test-NameLike {
    param([string]$Text, [bool]$NeedSurname = $false)
    if ($Text -notmatch '^[가-힣]{2,4}$') { return $false }
    if ($Text -match $script:NotName) { return $false }
    if ($NeedSurname) {
        if ($script:Surnames.IndexOf($Text[0]) -lt 0) { return $false }
        if ($Text.Length -eq 4 -and $Text -notmatch '^(남궁|황보|제갈|선우|독고|사공|서문)') { return $false }
    }
    return $true
}

function Split-Cells {
    param([string]$Line)
    if ($Line.Contains("`t")) { return ,($Line -split "`t") }
    if ($Line.Contains('|')) { return ,($Line -split '\|') }
    if ($Line.Contains(',')) { return ,($Line -split ',') }
    return ,@($Line)
}

# 한 줄 안에서 "성명 홍길동" 꼴을 찾아 번호에 가장 가까운 것을 돌려준다.
function Get-LabelName {
    param([string]$Line, [int]$Index, [string]$Mode)
    $best = ''; $bestDist = [int]::MaxValue
    if ($Mode -eq 'ocr') {
        foreach ($m in [regex]::Matches($Line, "(?:$($script:NameLabel))[:：]?([가-힣]{2,8})")) {
            $n = $m.Groups[1].Value -replace "(주민|계좌|번호|은행|고객|귀하|통장|예금|주소|발급|성명|님).*$", ''
            if ($n.Length -gt 4) { $n = $n.Substring(0, 3) }
            if (Test-NameLike $n) {
                $dist = [Math]::Abs($m.Index - $Index)
                if ($dist -lt $bestDist) { $bestDist = $dist; $best = $n }
            }
        }
        if ($best -eq '') {
            foreach ($m in [regex]::Matches($Line, '([가-힣]{2,4})(?:님|귀하)')) {
                $n = $m.Groups[1].Value
                if (Test-NameLike $n) { $best = $n; break }
            }
        }
    } else {
        $label = ($script:NameLabel -split '\|' | ForEach-Object { ($_.ToCharArray() -join '\s*') }) -join '|'
        foreach ($m in [regex]::Matches($Line, "(?:$label)\s*[:：]?[\s,|]*([가-힣](?:[ ]?[가-힣]){1,3})(?![가-힣])")) {
            $n = $m.Groups[1].Value -replace '\s', ''
            if (Test-NameLike $n) {
                $dist = [Math]::Abs($m.Index - $Index)
                if ($dist -lt $bestDist) { $bestDist = $dist; $best = $n }
            }
        }
    }
    return $best
}

function Get-FileNameName {
    param([string]$FileName)
    $base = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
    foreach ($t in [regex]::Split($base, '[^가-힣]+')) {
        if (Test-NameLike $t $true) { return $t }
    }
    return ''
}

# 돌려주는 값: @(이름, 출처)
# 출처 = header(표의 이름 칸) | label(같은 줄의 "성명" 뒤) | nearlabel(근처 줄의 "성명" 칸)
#        idcard(신분증에서 번호 바로 위) | guess(이름처럼 보이는 낱말) | filename(파일명) | ''
function Get-HitName {
    param([string[]]$Clean, [int]$I, [int]$Index, [string]$Mode, [string]$Kind, [int]$NameCol, [string]$FileName)
    $line = $Clean[$I]

    if ($Mode -eq 'doc' -and $NameCol -ge 0) {
        $cells = Split-Cells $line
        if ($NameCol -lt $cells.Count) {
            $n = $cells[$NameCol] -replace '\s', ''
            if (Test-NameLike $n) { return @($n, 'header') }
        }
    }
    $n = Get-LabelName $line $Index $Mode
    if ($n -ne '') { return @($n, 'label') }

    if ($Mode -eq 'ocr' -and $Kind -eq '주민등록번호') {
        for ($j = $I - 1; $j -ge [Math]::Max(0, $I - 3); $j--) {
            if ($Clean[$j] -match '^([가-힣]{2,4})(\(.*)?$' -and (Test-NameLike $Matches[1])) { return @($Matches[1], 'idcard') }
        }
    }

    # 근처 줄의 "성명" 칸: 같은 줄에 값이 있거나, 바로 다음 줄이 값인 경우
    $range = 6
    if ($Mode -eq 'ocr') { $range = 40 }
    $labelOnly = "^\s*(?:$((($script:NameLabel -split '\|') | ForEach-Object { ($_.ToCharArray() -join '\s*') }) -join '|'))\s*[:：]?\s*$"
    foreach ($d in 1..$range) {
        foreach ($j in @(($I - $d), ($I + $d))) {
            if ($j -lt 0 -or $j -ge $Clean.Count) { continue }
            $n = Get-LabelName $Clean[$j] 0 $Mode
            if ($n -ne '') { return @($n, 'nearlabel') }
            if ($Clean[$j] -match $labelOnly -and $j + 1 -lt $Clean.Count) {
                $v = $Clean[$j + 1] -replace '\s', ''
                if (Test-NameLike $v) { return @($v, 'nearlabel') }
            }
        }
    }

    # 이름처럼 보이는 낱말(성씨로 시작하는 한글 2~4자)
    $best = ''; $bestDist = [int]::MaxValue
    if ($Mode -eq 'doc') {
        foreach ($m in [regex]::Matches($line, '(?<![가-힣])[가-힣]{2,4}(?![가-힣])')) {
            if (Test-NameLike $m.Value $true) {
                $dist = [Math]::Abs($m.Index - $Index)
                if ($dist -lt $bestDist) { $bestDist = $dist; $best = $m.Value }
            }
        }
        if ($best -ne '') { return @($best, 'guess') }
    }
    foreach ($d in 1..4) {
        foreach ($j in @(($I - $d), ($I + $d))) {
            if ($j -lt 0 -or $j -ge $Clean.Count) { continue }
            $v = ($Clean[$j] -replace '\s', '') -replace '\(.*$', ''
            if (Test-NameLike $v $true) { return @($v, 'guess') }
        }
    }
    $n = Get-FileNameName $FileName
    if ($n -ne '') { return @($n, 'filename') }
    return @('', '')
}

# ---------- 운전면허증 (v3) ----------
# 운전면허증은 위에서부터 [면허번호(하이픈 3개, 2-2-6-2자리)] -> [이름] -> [주민등록번호] 순서로 적혀 있다.
# 사진에서 읽은 줄은 공백이 빠지고 하이픈이 '-'로 맞춰진 상태다. 하이픈이 점·쌍점 등으로 읽혀도 받아들인다.
$script:LicenseNo = '(?<!\d)\d{2}[-.:·_,;=]\d{2}[-.:·_,;=]\d{6}[-.:·_,;=]\d{2}(?!\d)'

# 면허증의 주민번호 줄을 너그럽게 읽는다: 숫자로 잘못 읽힌 영문자(O→0, I·l→1 등)를 고치고,
# 6자리와 7자리 사이에 무엇이 끼어 있어도(0~3글자) 주민번호로 본다. 생년월일·성별 자리가 맞아야 한다.
function Get-LooseRrnDigits {
    param([string]$Line)
    $t = $Line -creplace '[OoDQ]', '0' -creplace '[Il|!]', '1' -creplace 'Z', '2' -creplace 'S', '5' -creplace 'B', '8'
    $t = $t -replace '\s', ''
    $m = [regex]::Match($t, '(?<!\d)(\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01]))\D{0,3}([1-8]\d{6})(?!\d)')
    if ($m.Success) { return $m.Groups[1].Value + $m.Groups[2].Value }
    return ''
}

# ---------- 사업자등록번호 (v3.1) ----------
# 사업자등록번호는 3-2-5자리(예: 123-45-67890)이며 마지막 자리가 검증번호다.
$script:BizLabel = '사업자|등록번호|상호|회사|법인|업체|대표자|가맹점|사업장|공급자|공급받는|판매자|발행자|매장'

function Test-BizChecksum {
    param([string]$D)
    if ($D -notmatch '^\d{10}$') { return $false }
    $w = @(1, 3, 7, 1, 3, 7, 1, 3, 5)
    $sum = 0
    for ($k = 0; $k -lt 9; $k++) { $sum += ([int][string]$D[$k]) * $w[$k] }
    $sum += [Math]::Floor((([int][string]$D[8]) * 5) / 10)
    return (((10 - ($sum % 10)) % 10) -eq [int][string]$D[9])
}

# 상호(회사 이름): 번호와 같은 줄이나 가까운 줄(3줄 안)의 "상호·회사명·법인명·업체명·가맹점명" 뒤 글자
function Get-BizName {
    param([string[]]$Clean, [int]$I, [string]$Mode)
    $label = '(?:상\s*호\s*명?|회\s*사\s*명|법\s*인\s*명|업\s*체\s*명|가\s*맹\s*점\s*명?)'
    foreach ($d in 0..3) {
        foreach ($j in (@(($I - $d), ($I + $d)) | Select-Object -Unique)) {
            if ($j -lt 0 -or $j -ge $Clean.Count) { continue }
            $m = [regex]::Match($Clean[$j], $label + '\s*[:：]?\s*(.+)')
            if (-not $m.Success) { continue }
            $v = $m.Groups[1].Value
            if ($Mode -eq 'doc') { $v = ($v -split '\t|\s{2,}|\|')[0] }
            $v = ($v -split '대표|사업자|등록번호|전화|TEL|Tel|주소|성명|업태|종목|\d{3}-\d{2}-\d{5}')[0]
            $v = $v.Trim(' ', ':', '：', ',', '/', '-', '|')
            if ($v.Length -ge 2 -and $v.Length -le 40) { return @($v, 'label') }
        }
    }
    return @('', '')
}

# ---------- 번호 찾기: 번호 하나에 한 줄 ----------
function Find-Hits {
    # Only: '' = 둘 다, 'rrn' = 주민번호만(신분증 구역), 'acct' = 계좌번호만(통장 구역)
    param([string[]]$Lines, [string]$Mode = 'ocr', [string]$FileName = '', [string]$Only = '')
    $clean = Get-CleanLines -Lines $Lines -Mode $Mode
    $hits = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $rrnDigits = @{}
    $rrnPattern = '(?<![\d-])(\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01]))(-?)([1-8]\d{6})(?![\d-])'
    $headerCell = "^(?:$($script:NameLabel))$"

    # 기준점: '계좌' 글자나 은행 이름이 있는 줄, 그리고 주민번호 꼴이 있는 줄
    $anchorIdx = New-Object System.Collections.Generic.List[int]
    $rrnLineIdx = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $clean.Count; $i++) {
        if ($clean[$i] -match '계좌|구좌|예금주' -or (Get-LineBank $clean[$i]) -ne '') { $anchorIdx.Add($i) }
        if ($clean[$i] -match '(?<![\d-])\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])-[1-8]\d{6}(?![\d-])') { $rrnLineIdx.Add($i) }
    }
    $joined = ($clean -join "`n")
    $docHasKeyword = ($joined -match '계좌|구좌|예금주')
    $isLicense = ($joined -match '운전면허|DriverLicen|Driver.sLicen') -or ($Mode -eq 'ocr' -and ($joined -match '(?<!\d)[12]종' -or $joined -match $script:LicenseNo))
    $fileHasAcctWord = ($joined -match ($script:AcctKeyword + '|통장'))

    # 표의 이름 칸 위치를 줄마다 기억해 둔다.
    $nameCols = New-Object int[] $clean.Count
    $col = -1; $colCount = 0
    for ($i = 0; $i -lt $clean.Count; $i++) {
        if ($Mode -eq 'doc') {
            $cells = Split-Cells $clean[$i]
            if ($cells.Count -ge 2) {
                $foundHeader = $false
                for ($c = 0; $c -lt $cells.Count; $c++) {
                    if (($cells[$c] -replace '\s', '') -match $headerCell) { $col = $c; $colCount = $cells.Count; $foundHeader = $true; break }
                }
                if (-not $foundHeader -and $col -ge 0 -and [Math]::Abs($cells.Count - $colCount) -gt 2) { $col = -1 }
            } elseif ($col -ge 0) { $col = -1 }
        }
        $nameCols[$i] = $col
    }

    # 사진에서는 주민번호 가운데 하이픈이 점·쌍점 등으로 읽히기도 하므로 하이픈으로 고친다.
    if ($Mode -eq 'ocr') {
        for ($i = 0; $i -lt $clean.Count; $i++) {
            $clean[$i] = [regex]::Replace($clean[$i], '(?<!\d)(\d{6})[.:·_,;=]+(\d{7})(?!\d)', '$1-$2')
        }
    }
    # 주소 줄 위치: 주소 바로 위의 번호가 주민번호다.
    $addrPattern = '(특별시|광역시|자치시|자치도|[가-힣]{1,4}도[가-힣]|[가-힣]{1,4}시[가-힣]|[가-힣]{1,4}[군구][가-힣]).*(로|길|동|읍|면|리|번지|아파트|호|\d)'
    $addrIdx = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $clean.Count; $i++) {
        if ($clean[$i] -notmatch $rrnPattern -and $clean[$i] -match $addrPattern) { $addrIdx.Add($i) }
    }
    for ($i = 0; $i -lt $clean.Count; $i++) {
        if ($Only -eq 'acct') { break }
        $l = $clean[$i]
        foreach ($m in [regex]::Matches($l, $rrnPattern)) {
            $d = $m.Groups[1].Value + $m.Groups[3].Value
            $rrnDigits[$d] = $true
            if ($seen.ContainsKey("R$d")) { continue }
            $seen["R$d"] = $true
            $notes = @()
            if ($m.Groups[2].Value -ne '-') { $notes += '주민번호: 하이픈 없이 13자리로 적혀 있음 - 주민번호가 아닌 다른 번호일 수 있으니 확인' }
            if (-not (Test-RrnChecksum $d)) { $notes += '주민번호: 검증번호 계산이 맞지 않음 - 숫자가 틀렸거나 주민번호가 아닐 수 있으니 원본과 대조' }
            $nm = Get-HitName $clean $i $m.Index $Mode '주민등록번호' $nameCols[$i] $FileName
            $hits.Add([pscustomobject]@{
                    Kind = '주민등록번호'; Value = ($m.Groups[1].Value + '-' + $m.Groups[3].Value)
                    Name = $nm[0]; NameSource = $nm[1]; Bank = ''; BankSource = ''
                    Context = (Get-Snippet $l $m.Index $m.Length); Notes = $notes
                })
        }
    }

    # 운전면허증 패턴: 면허번호 줄 -> (3줄 안의) 이름 줄 -> 그 아래(2줄 안) 주민번호 줄
    if ($Mode -eq 'ocr' -and $Only -ne 'acct') {
        for ($i = 0; $i -lt $clean.Count; $i++) {
            if ($clean[$i] -notmatch $script:LicenseNo) { continue }
            $lname = ''; $nameLine = -1
            for ($j = $i + 1; $j -le [Math]::Min($clean.Count - 1, $i + 3); $j++) {
                $v = ($clean[$j] -replace '^(성명|이름)[:：]?', '') -replace '\(.*$', ''
                if ($v -match '^[가-힣]{2,4}$' -and (Test-NameLike $v)) { $lname = $v; $nameLine = $j; break }
            }
            $from = $i + 1
            if ($nameLine -ge 0) { $from = $nameLine + 1 }
            for ($j = $from; $j -le [Math]::Min($clean.Count - 1, $from + 1); $j++) {
                $d = Get-LooseRrnDigits $clean[$j]
                if ($d -eq '') { continue }
                $rrnDigits[$d] = $true
                $rrnLineIdx.Add($j)
                if ($seen.ContainsKey("R$d")) {
                    # 이미 찾은 주민번호: 이름이 확실하지 않으면 면허증 순서에 따른 이름으로 바꾼다
                    if ($lname -ne '') {
                        foreach ($h in $hits) {
                            if ($h.Kind -eq '주민등록번호' -and ($h.Value -replace '\D', '') -eq $d -and @('label', 'header', 'idcard') -notcontains $h.NameSource) {
                                $h.Name = $lname; $h.NameSource = 'idcard'
                            }
                        }
                    }
                    break
                }
                $seen["R$d"] = $true
                $notes = @('주민번호: 운전면허증 순서(면허번호 -> 이름 -> 주민번호)로 찾았음 - 원본과 대조')
                if (-not (Test-RrnChecksum $d)) { $notes += '주민번호: 검증번호 계산이 맞지 않음 - 숫자가 틀렸거나 주민번호가 아닐 수 있으니 원본과 대조' }
                $nm = @($lname, 'idcard')
                if ($lname -eq '') { $nm = Get-HitName $clean $j 0 $Mode '주민등록번호' -1 $FileName }
                $hits.Add([pscustomobject]@{
                        Kind = '주민등록번호'; Value = ($d.Substring(0, 6) + '-' + $d.Substring(6))
                        Name = $nm[0]; NameSource = $nm[1]; Bank = ''; BankSource = ''
                        Context = $clean[$j]; Notes = $notes
                    })
                break
            }
        }
    }

    if ($Mode -eq 'ocr' -and $Only -ne 'acct' -and $hits.Count -eq 0) {
        foreach ($ai in $addrIdx) {
            $done = $false
            for ($j = $ai - 1; $j -ge [Math]::Max(0, $ai - 2); $j--) {
                $d = $clean[$j] -replace '\D', ''
                if ($d.Length -eq 13 -and $d -match '^\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])[1-8]\d{6}$' -and $clean[$j] -notmatch '[가-힣]{2}') {
                    $rrnDigits[$d] = $true
                    $rrnLineIdx.Add($j)
                    $notes = @('주민번호: 주소 바로 위의 번호를 주민번호로 보았음(6자리-7자리 모양으로 읽히지 않음) - 원본과 대조')
                    if (-not (Test-RrnChecksum $d)) { $notes += '주민번호: 검증번호 계산이 맞지 않음 - 숫자가 틀렸거나 주민번호가 아닐 수 있으니 원본과 대조' }
                    $nm = Get-HitName $clean $j 0 $Mode '주민등록번호' -1 $FileName
                    $hits.Add([pscustomobject]@{
                            Kind = '주민등록번호'; Value = ($d.Substring(0, 6) + '-' + $d.Substring(6))
                            Name = $nm[0]; NameSource = $nm[1]; Bank = ''; BankSource = ''
                            Context = $clean[$j]; Notes = $notes
                        })
                    $done = $true; break
                }
            }
            if ($done) { break }
        }
    }

    for ($i = 0; $i -lt $clean.Count; $i++) {
        if ($Only -eq 'rrn') { break }
        $l = $clean[$i]
        if ($l -notmatch '\d{4}|\d-\d') { continue }
        $near = $l
        if ($i -gt 0) { $near = $clean[$i - 1] + "`n" + $near }
        if ($i + 1 -lt $clean.Count) { $near = $near + "`n" + $clean[$i + 1] }
        $nearKeyword = ($near -match $script:AcctKeyword)
        $cands = New-Object System.Collections.Generic.List[object]
        foreach ($m in [regex]::Matches($l, '(?<![\d-])\d{2,6}(?:-\d{1,6}){1,4}(?![\d-])')) { $cands.Add(@($m, $true)) }
        foreach ($m in [regex]::Matches($l, '(?<![\d-])\d{10,14}(?![\d-])')) { $cands.Add(@($m, $false)) }
        foreach ($c in $cands) {
            $m = $c[0]; $hyphen = $c[1]; $v = $m.Value
            $d = $v -replace '\D', ''
            if ($d.Length -lt 10 -or $d.Length -gt 14) { continue }
            if ($rrnDigits.ContainsKey($d)) { continue }
            if ($d -match '^01[016789]\d{7,8}$') { continue }            # 휴대전화
            if ($v -match '^0\d{1,2}-\d{3,4}-\d{4}$') { continue }       # 일반전화
            if ($v -match '^\d{3}-\d{2}-\d{5}$') { continue }            # 사업자등록번호
            if ($v -match '^\d{6}-\d{7}$') { continue }                  # 법인등록번호 꼴
            if ($v -match '^(19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])([01]\d|2[0-3])[0-5]\d([0-5]\d)?$') { continue }   # 날짜·시각
            # 운전면허증의 면허번호(2-2-6-2자리)는 계좌번호가 아니므로 버린다.
            $lineHasLabel = ($l -match '계좌|구좌')
            $licenseShape = ($v -match '^\d{2}-\d{2}-\d{6}-\d{2}$') -or ($Mode -eq 'ocr' -and $l -match $script:LicenseNo -and $d.Length -eq 12)
            if ($isLicense -and ($licenseShape -or $Mode -eq 'ocr')) { continue }
            if ($licenseShape -and -not $lineHasLabel) { continue }
            if ($licenseShape -and $l.IndexOf('계좌') -gt $m.Index) { continue }      # '계좌' 글자보다 앞에 있는 면허번호 모양
            # 신분증 사진(주민번호가 있고 계좌·은행 낱말이 없음)에서는 계좌번호를 찾지 않는다.
            if ($Mode -eq 'ocr' -and $rrnDigits.Count -gt 0 -and -not $fileHasAcctWord) { continue }
            # 주민번호 위(3줄 안)에 나열된 번호는 운전면허번호이므로 버린다.
            if ($Mode -eq 'ocr' -and -not $lineHasLabel) {
                $aboveRrn = $false
                foreach ($r in $rrnLineIdx) { if ($r -gt $i -and $r -le $i + 3) { $aboveRrn = $true; break } }
                if ($aboveRrn) { continue }
            }
            $tier = 1
            if ($Mode -eq 'doc') {
                if ($hyphen) { if (-not ($nearKeyword -or $docHasKeyword)) { continue } }
                else { if (-not $nearKeyword) { continue } }
            }
            if ($seen.ContainsKey("A$v")) { continue }
            $seen["A$v"] = $true
            $notes = @()
            if (-not $nearKeyword -and -not ($Mode -eq 'ocr' -and $fileHasAcctWord)) { $notes += "계좌번호: 주변에 '계좌'·은행 이름이 없음 - 계좌번호가 맞는지 확인" }
            elseif ($Mode -eq 'doc' -and -not $hyphen) { $notes += '계좌번호: 하이픈 없는 숫자 - 금액·관리번호 같은 다른 숫자가 아닌지 확인' }
            $bk = Get-HitBank $clean $i $m.Index $Mode
            $nm = Get-HitName $clean $i $m.Index $Mode '계좌번호' $nameCols[$i] $FileName
            $hits.Add([pscustomobject]@{
                    Kind = '계좌번호'; Value = $v; Tier = $tier
                    Name = $nm[0]; NameSource = $nm[1]; Bank = $bk[0]; BankSource = $bk[1]
                    Context = (Get-Snippet $l $m.Index $m.Length); Notes = $notes
                })
        }
    }

    # 사업자등록번호: 3-2-5자리. 하이픈이 있으면 주변에 상호·사업자 같은 낱말이 있거나 검증번호가 맞을 때,
    # 하이픈 없는 10자리는 주변 낱말이 있고 검증번호까지 맞을 때만 가져온다.
    $bizDigits = @{}
    for ($i = 0; $i -lt $clean.Count; $i++) {
        $l = $clean[$i]
        if ($l -notmatch '\d{3}') { continue }
        $near = $l
        if ($i -gt 0) { $near = $clean[$i - 1] + "`n" + $near }
        if ($i + 1 -lt $clean.Count) { $near = $near + "`n" + $clean[$i + 1] }
        $labelNear = ($near -match $script:BizLabel)
        foreach ($m in [regex]::Matches($l, '(?<![\d-])(\d{3})(-?)(\d{2})(-?)(\d{5})(?![\d-])')) {
            $d = $m.Groups[1].Value + $m.Groups[3].Value + $m.Groups[5].Value
            $hyphen = ($m.Groups[2].Value -eq '-' -and $m.Groups[4].Value -eq '-')
            $ok = Test-BizChecksum $d
            if ($hyphen) { if (-not ($labelNear -or $ok)) { continue } }
            else { if (-not ($labelNear -and $ok)) { continue } }
            $bizDigits[$d] = $true
            if ($seen.ContainsKey("B$d")) { continue }
            $seen["B$d"] = $true
            $notes = @()
            if (-not $ok) { $notes += '사업자등록번호: 검증번호 계산이 맞지 않음 - 숫자가 틀렸거나 다른 번호일 수 있으니 원본과 대조' }
            if (-not $labelNear) { $notes += "사업자등록번호: 주변에 '상호'·'사업자' 같은 낱말이 없음 - 사업자등록번호가 맞는지 확인" }
            $nm = Get-BizName $clean $i $Mode
            $hits.Add([pscustomobject]@{
                    Kind = '사업자등록번호'; Value = ($d.Substring(0, 3) + '-' + $d.Substring(3, 2) + '-' + $d.Substring(5))
                    Name = $nm[0]; NameSource = $nm[1]; Bank = ''; BankSource = ''
                    Context = (Get-Snippet $l $m.Index $m.Length); Notes = $notes
                })
        }
    }
    # 사업자등록번호로 본 숫자는 계좌번호 후보에서 뺀다.
    if ($bizDigits.Count -gt 0) {
        $keep = New-Object System.Collections.Generic.List[object]
        foreach ($h in $hits) {
            if ($h.Kind -eq '계좌번호' -and $bizDigits.ContainsKey(($h.Value -replace '\D', ''))) { continue }
            $keep.Add($h)
        }
        $hits = $keep
    }

    # 무엇을 확인해야 하는지 항목별로 적는다.
    $acctCount = @($hits | Where-Object { $_.Kind -eq '계좌번호' }).Count
    foreach ($h in $hits) {
        $notes = New-Object System.Collections.Generic.List[string]
        if ($h.Kind -eq '사업자등록번호') {
            if ($h.Name -eq '') { $notes.Add('상호: 찾지 못함 - 원본을 보고 직접 입력') }
        } else {
        switch ($h.NameSource) {
            '' { $notes.Add('이름: 찾지 못함 - 원본을 보고 직접 입력') }
            'nearlabel' { if ($Mode -eq 'doc') { $notes.Add("이름: 번호와 다른 줄의 '성명' 칸에서 가져옴 - 이 번호의 주인이 맞는지 확인") } }
            'guess' { $notes.Add('이름: 표시가 없어 이름처럼 보이는 낱말을 골랐음 - 틀릴 가능성이 높으니 확인') }
            'filename' { $notes.Add('이름: 내용에서 못 찾아 파일명에서 가져옴 - 맞는지 확인') }
        }
        }
        if ($h.Kind -eq '계좌번호') {
            switch ($h.BankSource) {
                '' { $notes.Add('은행: 찾지 못함 - 원본을 보고 직접 입력') }
                'near' { if ($Mode -eq 'doc') { $notes.Add('은행: 번호와 다른 줄에서 가져옴 - 이 계좌의 은행이 맞는지 확인') } }
            }
            if ($Mode -eq 'ocr' -and $acctCount -gt 1) { $notes.Add("계좌번호: 이 파일에서 후보가 ${acctCount}개 나옴 - 어느 것이 실제 계좌번호인지 확인") }
        }
        foreach ($x in $h.Notes) { $notes.Add($x) }
        if ($Mode -eq 'ocr') {
            if ($h.Kind -eq '주민등록번호') { $notes.Add('주민번호 숫자: 사진·PDF에서 읽은 값 - 원본과 13자리 모두 대조') }
            elseif ($h.Kind -eq '계좌번호') { $notes.Add('계좌번호 숫자: 사진·PDF에서 읽은 값 - 원본과 한 자리씩 대조') }
            else { $notes.Add('사업자등록번호 숫자: 사진·PDF에서 읽은 값 - 원본과 10자리 모두 대조') }
            if ($h.Name -ne '') {
                if ($h.Kind -eq '사업자등록번호') { $notes.Add('상호 글자: 사진·PDF에서 읽은 값 - 원본과 대조') }
                else { $notes.Add('이름 글자: 사진·PDF에서 읽은 값 - 원본과 대조') }
            }
        }
        $numbered = @()
        for ($k = 0; $k -lt $notes.Count; $k++) { $numbered += ("{0}) {1}" -f ($k + 1), $notes[$k]) }
        $h | Add-Member -NotePropertyName Check -NotePropertyValue ($numbered -join "`n")
    }
    return ,$hits.ToArray()
}

# ---------- 사진·PDF 한 쪽 안에 신분증과 통장이 함께 있을 때 구역을 나눈다 ----------
# 신분증 구역에서는 이름+주민번호만, 통장 구역에서는 이름+은행+계좌번호만 뽑는다.
# 운전면허증 표시: '운전면허' 글자 또는 '1종'·'2종'
$script:LicenseMarker = '운전면허|DriverLicen|Driver.sLicen|(?<!\d)[12]종|' + $script:LicenseNo
$script:IdMarker = '주민등록증|' + $script:LicenseMarker
$script:BankMarker = '통장|계좌|구좌|예금주|은행|뱅크|농협|신협|새마을금고|우체국|수협|KOOKMIN|KBSTAR|(?<![A-Za-z0-9])(KB|NH|IBK|MG)(?![A-Za-z])|(?<![A-Za-z0-9])(KB|NH)BANK'

function Get-OcrSegments {
    param([string[]]$Clean)
    $types = New-Object string[] $Clean.Count
    $cur = ''
    $idStart = -1      # 지금 신분증 구역이 시작된 줄
    $idRrn = -1        # 지금 신분증 구역에서 주민번호가 나온 줄
    $rrnLine = '(?<![\d-])\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])[-.:·_,;=][1-8]\d{6}(?![\d-])'
    for ($i = 0; $i -lt $Clean.Count; $i++) {
        $l = $Clean[$i]
        $isRrn = ($l -match $rrnLine)
        if ($l -match '계좌번호') { $cur = 'bank' }
        elseif ($l -match $script:IdMarker) {
            if ($cur -ne 'id') { $cur = 'id'; $idStart = $i; $idRrn = -1 }
        }
        elseif ($l -match $script:BankMarker) { $cur = 'bank' }
        elseif ($cur -ne 'id' -and $isRrn) {
            # 제목을 못 읽은 신분증: 주민번호 줄에서 신분증 구역을 시작하고, 바로 위의 이름·번호(면허번호) 줄도 함께 넣는다.
            $cur = 'id'; $idStart = $i; $idRrn = -1
            $nameTaken = $false
            for ($j = $i - 1; $j -ge [Math]::Max(0, $i - 3); $j--) {
                if ($Clean[$j] -match $script:BankMarker) { break }
                if ($Clean[$j] -match '^[\d\-.]{8,}$') { $types[$j] = 'id' }
                elseif (-not $nameTaken -and $Clean[$j] -match '^[가-힣]{2,4}(\(.*)?$') { $types[$j] = 'id'; $nameTaken = $true }
                else { break }
            }
        }
        elseif ($cur -eq 'id') {
            # 신분증 구역은 주민번호와 그 아래 주소(2줄)까지다. 그 뒤는 신분증이 끝난 것으로 보고
            # 계좌번호를 찾을 수 있는 구역(post)으로 바꾼다. 주민번호 없이 8줄이 지나도 끝낸다.
            if ($idRrn -ge 0 -and $i -gt $idRrn + 2) { $cur = 'post' }
            elseif ($idRrn -lt 0 -and $i -gt $idStart + 8) { $cur = 'post' }
        }
        if ($cur -eq 'id' -and $isRrn -and $idRrn -lt 0) { $idRrn = $i }
        $types[$i] = $cur
    }
    # 신분증이 끝난 뒤의 구역(post)이나 표시가 없는 구역 바로 다음이 통장 구역이면 하나의 통장 구역으로 합친다.
    # (통장에서는 계좌번호가 은행 이름보다 먼저 읽히는 일이 많다)
    for ($i = $Clean.Count - 2; $i -ge 0; $i--) {
        if (($types[$i] -eq 'post' -or [string]::IsNullOrEmpty($types[$i])) -and $types[$i + 1] -eq 'bank') { $types[$i] = 'bank' }
    }
    $segments = New-Object System.Collections.Generic.List[object]
    $start = 0
    for ($i = 1; $i -le $Clean.Count; $i++) {
        if ($i -eq $Clean.Count -or $types[$i] -ne $types[$start]) {
            $segments.Add(@{ Type = $types[$start]; Lines = @($Clean[$start..($i - 1)]) })
            $start = $i
        }
    }
    return ,$segments.ToArray()
}

# Pages: 쪽마다 읽은 글자 줄 배열의 목록 (사진은 1쪽)
function Find-OcrHits {
    # AcctOnlyPages: 계좌번호만 더 가져올 줄 묶음 / RrnOnlyPages: 검증번호가 맞는 주민번호만 더 가져올 줄 묶음
    param([object[]]$Pages, [string]$FileName = '', [object[]]$AcctOnlyPages = @(), [object[]]$RrnOnlyPages = @())
    $all = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $work = New-Object System.Collections.Generic.List[object]
    foreach ($page in $Pages) { $work.Add(@($page, '')) }
    foreach ($page in $AcctOnlyPages) { $work.Add(@($page, 'acct')) }
    foreach ($page in $RrnOnlyPages) { $work.Add(@($page, 'rrn')) }
    foreach ($w in $work) {
        $page = $w[0]; $take = $w[1]
        $clean = Get-CleanLines -Lines ([string[]]$page) -Mode 'ocr'
        if ($clean.Count -eq 0) { continue }
        $segments = Get-OcrSegments $clean
        $kinds = @($segments | ForEach-Object { $_.Type } | Where-Object { $_ -ne '' } | Select-Object -Unique)
        foreach ($seg in $segments) {
            $only = ''
            if ($seg.Type -eq 'id') { $only = 'rrn' }
            elseif ($seg.Type -eq 'bank' -or $seg.Type -eq 'post') { $only = 'acct' }
            elseif ($kinds.Count -gt 0) { continue }      # 구역이 나뉜 쪽에서 제목 앞의 자투리 글자는 건너뛴다
            foreach ($h in (Find-Hits -Lines $seg.Lines -Mode 'ocr' -FileName $FileName -Only $only)) {
                if ($take -eq 'acct' -and $h.Kind -ne '계좌번호') { continue }
                if ($take -eq 'rrn' -and ($h.Kind -ne '주민등록번호' -or -not (Test-RrnChecksum ($h.Value -replace '\D', '')))) { continue }
                $key = $h.Kind + '|' + ($h.Value -replace '\D', '')
                if ($seen.ContainsKey($key)) { continue }
                $seen[$key] = $true
                $all.Add($h)
            }
        }
    }
    return ,$all.ToArray()
}

# ---------- 사진 속 글자 위치로 좌우에 나란히 놓인 문서를 나눈다 ----------
# LineWords: 줄마다 낱말 목록. 낱말 = @{ T = 글자; X = 왼쪽; R = 오른쪽; Y = 위; H = 높이 }
function Split-OcrColumns {
    param([object[]]$LineWords)
    $frags = New-Object System.Collections.Generic.List[object]
    $gapMids = New-Object System.Collections.Generic.List[double]
    $order = 0
    foreach ($words in $LineWords) {
        $ws = @($words | Sort-Object { $_.X })
        if ($ws.Count -eq 0) { continue }
        $cur = New-Object System.Collections.Generic.List[object]
        $cur.Add($ws[0])
        $parts = New-Object System.Collections.Generic.List[object]
        for ($k = 1; $k -lt $ws.Count; $k++) {
            $h = [Math]::Max([double]$ws[$k].H, [double]$ws[$k - 1].H)
            $gap = [double]$ws[$k].X - [double]$ws[$k - 1].R
            if ($gap -gt 2.5 * $h) {       # 낱말 사이가 글자 높이의 2.5배보다 넓으면 다른 문서로 본다
                $parts.Add($cur.ToArray()); $cur = New-Object System.Collections.Generic.List[object]
                $gapMids.Add(([double]$ws[$k].X + [double]$ws[$k - 1].R) / 2)
            }
            $cur.Add($ws[$k])
        }
        $parts.Add($cur.ToArray())
        foreach ($p in $parts) {
            $frags.Add([pscustomobject]@{
                    Text = (($p | ForEach-Object { $_.T }) -join ' ')
                    X = [double]$p[0].X; R = [double]$p[$p.Count - 1].R
                    Y = [double](($p | ForEach-Object { $_.Y } | Measure-Object -Minimum).Minimum); Order = $order
                })
            $order++
        }
    }
    if ($gapMids.Count -lt 2) { return ,@($frags | ForEach-Object { $_.Text }) }
    $sortedMids = @($gapMids | Sort-Object)
    $splitX = $sortedMids[[int][Math]::Floor($sortedMids.Count / 2)]
    $left = @($frags | Where-Object { (($_.X + $_.R) / 2) -lt $splitX } | Sort-Object Y, Order)
    $right = @($frags | Where-Object { (($_.X + $_.R) / 2) -ge $splitX } | Sort-Object Y, Order)
    return ,@(@($left | ForEach-Object { $_.Text }) + @($right | ForEach-Object { $_.Text }))
}

# ---------- 글자 구조만 남기고 개인정보를 가린 줄 (문제 원인을 살필 때 쓴다) ----------
# 숫자는 #, 한글은 ○로 바꾸되 문서 종류를 알려 주는 낱말만 그대로 둔다.
function Get-MaskedLine {
    param([string]$Line)
    $keep = '주민등록증|자동차운전면허증|운전면허증|운전면허|면허|[12]종|보통|대형|계좌번호|계좌|구좌|예금주|성명|이름|통장사본|통장|은행|뱅크|농협|신협|새마을금고|우체국|수협|국민|신한|우리|하나|기업|제주|카카오|케이|토스|고객|번호|발급|님|귀하'
    $sb = New-Object System.Text.StringBuilder
    $pos = 0
    foreach ($m in [regex]::Matches($Line, $keep)) {
        [void]$sb.Append(($Line.Substring($pos, $m.Index - $pos) -replace '[가-힣]', '○'))
        [void]$sb.Append('«' + $m.Value + '»')
        $pos = $m.Index + $m.Length
    }
    [void]$sb.Append(($Line.Substring($pos) -replace '[가-힣]', '○'))
    $out = $sb.ToString() -replace '«([12])종»', '«$1종»'
    $out = [regex]::Replace($out, '(?<!«)\d', '#')
    return ($out -replace '[«»]', '')
}

# 읽은 결과가 얼마나 믿을 만한지 평가한다.
# Good = 번호를 찾았고, 주민번호의 검증번호가 모두 맞고, 통장 표시가 있으면 계좌번호도 찾은 경우
function Get-ReadQuality {
    param([string[]]$Lines)
    if ($null -eq $Lines -or $Lines.Count -eq 0) { return @{ Score = 0; Good = $false; Chars = 0; Acct = 0; ValidRrn = 0; SawBank = $false; SawId = $false } }
    $joined = (($Lines -join "`n") -replace '[ \t]', '')
    $chars = [regex]::Matches($joined, '[가-힣0-9]').Count
    $hits = Find-OcrHits -Pages @(, $Lines) -FileName ''
    $validRrn = 0; $badRrn = 0; $acct = 0; $biz = 0
    foreach ($h in $hits) {
        if ($h.Kind -eq '주민등록번호') {
            if (Test-RrnChecksum ($h.Value -replace '\D', '')) { $validRrn++ } else { $badRrn++ }
        } elseif ($h.Kind -eq '계좌번호') { $acct++ } else { $biz++ }
    }
    $score = $validRrn * 3000 + $acct * 1000 + $badRrn * 300 + $biz * 500 + $chars
    $wantsAcct = ($joined -match '통장|계좌')
    $wantsRrn = ($joined -match $script:IdMarker)
    $good = ($hits.Count -gt 0) -and ($badRrn -eq 0) -and (-not ($wantsAcct -and $acct -eq 0)) -and (-not ($wantsRrn -and $validRrn -eq 0))
    return @{ Score = $score; Good = $good; Chars = $chars; Acct = $acct; ValidRrn = $validRrn; SawBank = [bool]($joined -match $script:BankMarker); SawId = [bool]$wantsRrn }
}
