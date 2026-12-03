# 파일 형식별로 글자를 꺼내는 부분. 모두 PC 안에서만 처리한다.

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Get-Cp949 {
    try { return [System.Text.Encoding]::GetEncoding(949) }
    catch {
        [System.Text.Encoding]::RegisterProvider([System.Text.CodePagesEncodingProvider]::Instance)
        return [System.Text.Encoding]::GetEncoding(949)
    }
}

function Split-TextLines {
    param([string]$Text)
    return ,($Text -split "\r\n|\n|\r")
}

# ---------- 일반 글자 파일 (txt, csv, html 등) ----------
function Convert-BytesToText {
    param([byte[]]$Bytes)
    if ($Bytes.Length -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) {
        return [System.Text.Encoding]::UTF8.GetString($Bytes, 3, $Bytes.Length - 3)
    }
    if ($Bytes.Length -ge 2 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) {
        return [System.Text.Encoding]::Unicode.GetString($Bytes, 2, $Bytes.Length - 2)
    }
    if ($Bytes.Length -ge 2 -and $Bytes[0] -eq 0xFE -and $Bytes[1] -eq 0xFF) {
        return [System.Text.Encoding]::BigEndianUnicode.GetString($Bytes, 2, $Bytes.Length - 2)
    }
    try {
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        return $strict.GetString($Bytes)
    } catch {
        return (Get-Cp949).GetString($Bytes)
    }
}

function Test-LooksLikeText {
    param([byte[]]$Bytes)
    $n = [Math]::Min($Bytes.Length, 4096)
    if ($n -eq 0) { return $false }
    if ($Bytes.Length -ge 2 -and (($Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) -or ($Bytes[0] -eq 0xFE -and $Bytes[1] -eq 0xFF))) { return $true }
    for ($i = 0; $i -lt $n; $i++) {
        $b = $Bytes[$i]
        if ($b -eq 0 -or ($b -lt 9) -or ($b -gt 13 -and $b -lt 27)) { return $false }
    }
    return $true
}

# ---------- 형식을 모르는 파일: 바이트에서 글자처럼 보이는 부분만 훑는다 ----------
function Read-RawScan {
    param([byte[]]$Bytes)
    $out = New-Object System.Collections.Generic.List[string]
    $texts = @()
    $texts += [System.Text.Encoding]::GetEncoding(28591).GetString($Bytes)
    $texts += [System.Text.Encoding]::Unicode.GetString($Bytes, 0, $Bytes.Length - ($Bytes.Length % 2))
    if ($Bytes.Length -gt 2) {
        $len = $Bytes.Length - 1
        $texts += [System.Text.Encoding]::Unicode.GetString($Bytes, 1, $len - ($len % 2))
    }
    foreach ($t in $texts) {
        foreach ($part in [regex]::Split($t, '[\x00-\x08\x0A-\x1F�]+')) {
            if ($part.Length -ge 2 -and $part -match '\d{4}|\d-\d|계좌|구좌|예금주|은행|뱅크|농협|신협|금고|우체국|수협') {
                if ($part.Length -gt 2000) {
                    foreach ($m in [regex]::Matches($part, '.{0,60}\d[\d\- ]{8,20}\d.{0,60}')) { $out.Add($m.Value) }
                } else { $out.Add($part) }
            }
        }
    }
    return ,$out.ToArray()
}

# ---------- 압축(zip) 구조 문서: docx, xlsx, pptx, hwpx, odt 등 ----------
function Convert-XmlToLines {
    param([string]$Xml)
    # 표의 한 줄은 글자에서도 한 줄로 만들고, 칸은 탭으로 나눈다.
    $rowEval = [System.Text.RegularExpressions.MatchEvaluator] {
        param($m)
        $r = $m.Value -replace '</(w:tc|hp:tc|a:tc|table:table-cell)>', "`t"
        $r = $r -replace '</(w:p|hp:p|a:p|text:p)>|<(w:br|a:br|text:line-break)\b[^>]*>', ' '
        $r = $r -replace '<[^>]+>', ''
        return ($r -replace '[\r\n]+', ' ') + "`n"
    }
    $opt = [System.Text.RegularExpressions.RegexOptions]::Singleline
    $t = [regex]::Replace($Xml, '<(w:tr|hp:tr|a:tr|table:table-row)\b(?:(?!<\1\b).)*?</\1>', $rowEval, $opt)
    $t = $t -replace '</(w:p|hp:p|a:p|text:p|text:h)>|<(w:br|a:br|text:line-break)\b[^>]*>', "`n"
    $t = $t -replace '<[^>]+>', ''
    $t = [System.Net.WebUtility]::HtmlDecode($t)
    return ,(Split-TextLines $t)
}

function Read-ZipEntryBytes {
    param($Entry)
    $s = $Entry.Open()
    try {
        $ms = New-Object System.IO.MemoryStream
        $s.CopyTo($ms)
        return ,$ms.ToArray()
    } finally { $s.Dispose() }
}

function Read-Xlsx {
    param($Zip)
    $lines = New-Object System.Collections.Generic.List[string]
    $shared = New-Object System.Collections.Generic.List[string]
    $ss = $Zip.Entries | Where-Object { $_.FullName -eq 'xl/sharedStrings.xml' } | Select-Object -First 1
    $opt = [System.Text.RegularExpressions.RegexOptions]::Singleline
    if ($ss) {
        $xml = [System.Text.Encoding]::UTF8.GetString((Read-ZipEntryBytes $ss))
        foreach ($m in [regex]::Matches($xml, '<si\b[^>]*?(?:/>|>(.*?)</si>)', $opt)) {
            $v = $m.Groups[1].Value -replace '<rPh\b.*?</rPh>', ''
            $v = $v -replace '<[^>]+>', ''
            $shared.Add([System.Net.WebUtility]::HtmlDecode($v))
        }
    }
    foreach ($e in ($Zip.Entries | Where-Object { $_.FullName -match '^xl/worksheets/[^/]+\.xml$' })) {
        $xml = [System.Text.Encoding]::UTF8.GetString((Read-ZipEntryBytes $e))
        foreach ($row in [regex]::Matches($xml, '<row\b[^>]*>(.*?)</row>', $opt)) {
            $cells = New-Object System.Collections.Generic.List[string]
            $any = $false
            foreach ($c in [regex]::Matches($row.Groups[1].Value, '<c\b([^>]*?)(?:/>|>(.*?)</c>)', $opt)) {
                $attr = $c.Groups[1].Value
                $inner = $c.Groups[2].Value
                $val = ''
                if ($attr -match 't="s"') {
                    if ($inner -match '<v>(\d+)</v>') { $idx = [int]$Matches[1]; if ($idx -lt $shared.Count) { $val = $shared[$idx] } }
                } elseif ($attr -match 't="inlineStr"') {
                    $val = [System.Net.WebUtility]::HtmlDecode(($inner -replace '<[^>]+>', ''))
                } elseif ($inner -match '<v>(.*?)</v>') {
                    $val = [System.Net.WebUtility]::HtmlDecode($Matches[1])
                    if ($val -match '^\d+\.?\d*E\+\d+$') { try { $val = ([decimal][double]$val).ToString() } catch { } }
                }
                # 칸 위치(A, B, C...)에 맞춰 넣어서 빈칸이 있어도 열이 밀리지 않게 한다.
                $colIdx = $cells.Count
                if ($attr -match '\br="([A-Z]+)\d+"') {
                    $colIdx = 0
                    foreach ($ch in $Matches[1].ToCharArray()) { $colIdx = $colIdx * 26 + ([int]$ch - 64) }
                    $colIdx--
                }
                if ($colIdx -gt 500) { continue }
                while ($cells.Count -lt $colIdx) { $cells.Add('') }
                $val = $val -replace '[\t\r\n]+', ' '
                if ($cells.Count -eq $colIdx) { $cells.Add($val) } else { $cells[$colIdx] = $val }
                if ($val -ne '') { $any = $true }
            }
            if ($any) { $lines.Add(($cells -join "`t")) }
        }
    }
    return ,$lines.ToArray()
}

function Read-ZipDoc {
    param([string]$Path, [string]$Ext)
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $names = @($zip.Entries | ForEach-Object { $_.FullName })
        if ($names -contains 'xl/workbook.xml') { return ,(Read-Xlsx $zip) }
        $isOffice = ($names -contains 'word/document.xml') -or (@($names | Where-Object { $_ -match '^ppt/slides/' }).Count -gt 0) -or
        (@($names | Where-Object { $_ -match '^Contents/section\d+\.xml$' }).Count -gt 0) -or ($names -contains 'content.xml')
        $lines = New-Object System.Collections.Generic.List[string]
        foreach ($e in $zip.Entries) {
            if ($e.Length -eq 0 -or $e.Length -gt 100MB) { continue }
            $n = $e.FullName
            if ($n -match '\.(xml|html?|txt|csv|json)$') {
                if ($n -match '(styles|theme|settings|fontTable|webSettings|\[Content_Types\])') { continue }
                $text = Convert-BytesToText (Read-ZipEntryBytes $e)
                if ($n -match '\.(xml|html?)$') { $lines.AddRange([string[]](Convert-XmlToLines $text)) }
                else { $lines.AddRange([string[]](Split-TextLines $text)) }
            } elseif (-not $isOffice) {
                $lines.AddRange([string[]](Read-RawScan (Read-ZipEntryBytes $e)))
            }
        }
        return ,$lines.ToArray()
    } finally { $zip.Dispose() }
}

# ---------- OLE 복합 파일 (hwp, doc, xls, ppt의 겉 구조) ----------
function Read-CfbStreams {
    param([byte[]]$B)
    $ss = 1 -shl [BitConverter]::ToUInt16($B, 30)
    $miniSs = 1 -shl [BitConverter]::ToUInt16($B, 32)
    $firstDir = [BitConverter]::ToInt32($B, 48)
    $miniCutoff = [BitConverter]::ToInt32($B, 56)
    $firstMiniFat = [BitConverter]::ToInt32($B, 60)
    $firstDifat = [BitConverter]::ToInt32($B, 68)
    $per = [int]($ss / 4)

    $fatSectors = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt 109; $i++) {
        $v = [BitConverter]::ToInt32($B, 76 + 4 * $i)
        if ($v -ge 0) { $fatSectors.Add($v) }
    }
    $d = $firstDifat; $guard = 0
    while ($d -ge 0 -and $guard -lt 10000) {
        $off = ($d + 1) * $ss
        for ($i = 0; $i -lt $per - 1; $i++) {
            $v = [BitConverter]::ToInt32($B, $off + 4 * $i)
            if ($v -ge 0) { $fatSectors.Add($v) }
        }
        $d = [BitConverter]::ToInt32($B, $off + 4 * ($per - 1)); $guard++
    }
    $fat = New-Object int[] ($fatSectors.Count * $per)
    for ($i = 0; $i -lt $fatSectors.Count; $i++) {
        $off = ($fatSectors[$i] + 1) * $ss
        if ($off + $ss -le $B.Length) { [System.Buffer]::BlockCopy($B, $off, $fat, $i * $ss, $ss) }
    }
    $readChain = {
        param([int]$start, [long]$size)
        $ms = New-Object System.IO.MemoryStream
        $s = $start; $g = 0
        while ($s -ge 0 -and $s -lt $fat.Length -and $g -lt 2000000) {
            $off = ($s + 1) * $ss
            if ($off -ge $B.Length) { break }
            $ms.Write($B, $off, [Math]::Min($ss, $B.Length - $off))
            $s = $fat[$s]; $g++
        }
        $arr = $ms.ToArray()
        if ($size -ge 0 -and $size -lt $arr.Length) { $r = New-Object byte[] $size; [Array]::Copy($arr, $r, $size); return ,$r }
        return ,$arr
    }
    $dir = & $readChain $firstDir -1
    $count = [int]($dir.Length / 128)
    $entries = @()
    for ($i = 0; $i -lt $count; $i++) {
        $o = $i * 128
        $nameLen = [BitConverter]::ToUInt16($dir, $o + 64)
        $name = ''
        if ($nameLen -ge 2 -and $nameLen -le 64) { $name = [System.Text.Encoding]::Unicode.GetString($dir, $o, $nameLen - 2) }
        $entries += [pscustomobject]@{
            Name = $name; Type = $dir[$o + 66]
            Left = [BitConverter]::ToInt32($dir, $o + 68); Right = [BitConverter]::ToInt32($dir, $o + 72); Child = [BitConverter]::ToInt32($dir, $o + 76)
            Start = [BitConverter]::ToInt32($dir, $o + 116); Size = [long][BitConverter]::ToUInt32($dir, $o + 120)
        }
    }
    $streams = @{}
    if ($entries.Count -eq 0) { return $streams }
    $mini = & $readChain $entries[0].Start $entries[0].Size
    $miniFatBytes = & $readChain $firstMiniFat -1
    $miniFat = New-Object int[] ([int]($miniFatBytes.Length / 4))
    [System.Buffer]::BlockCopy($miniFatBytes, 0, $miniFat, 0, $miniFat.Length * 4)

    $stack = New-Object System.Collections.Generic.Stack[object]
    if ($entries[0].Child -ge 0) { $stack.Push(@($entries[0].Child, '')) }
    $visited = @{}
    while ($stack.Count -gt 0) {
        $item = $stack.Pop(); $id = $item[0]; $prefix = $item[1]
        if ($id -lt 0 -or $id -ge $entries.Count -or $visited.ContainsKey($id)) { continue }
        $visited[$id] = $true
        $e = $entries[$id]
        $stack.Push(@($e.Left, $prefix)); $stack.Push(@($e.Right, $prefix))
        if ($e.Type -eq 1) { $stack.Push(@($e.Child, ($prefix + $e.Name + '/'))) }
        elseif ($e.Type -eq 2) {
            if ($e.Size -lt $miniCutoff) {
                $ms = New-Object System.IO.MemoryStream
                $s = $e.Start; $g = 0
                while ($s -ge 0 -and $s -lt $miniFat.Length -and $g -lt 1000000) {
                    $off = $s * $miniSs
                    if ($off -ge $mini.Length) { break }
                    $ms.Write($mini, $off, [Math]::Min($miniSs, $mini.Length - $off))
                    $s = $miniFat[$s]; $g++
                }
                $arr = $ms.ToArray()
                if ($e.Size -lt $arr.Length) { $r = New-Object byte[] $e.Size; [Array]::Copy($arr, $r, $e.Size); $arr = $r }
                $streams[$prefix + $e.Name] = $arr
            } else {
                $streams[$prefix + $e.Name] = (& $readChain $e.Start $e.Size)
            }
        }
    }
    return $streams
}

# ---------- 구형 엑셀(xls): 숫자로 저장된 칸에서 긴 숫자를 꺼낸다 ----------
function Read-XlsNumbers {
    param([byte[]]$W)
    $out = New-Object System.Collections.Generic.List[string]
    $pos = 0
    while ($pos + 4 -le $W.Length) {
        $id = [BitConverter]::ToUInt16($W, $pos); $len = [BitConverter]::ToUInt16($W, $pos + 2); $pos += 4
        if ($pos + $len -gt $W.Length) { break }
        if ($id -eq 0x0203 -and $len -ge 14) {
            $v = [BitConverter]::ToDouble($W, $pos + 6)
            if ($v -ge 1e9 -and $v -lt 1e15 -and $v -eq [Math]::Floor($v)) { $out.Add(([decimal]$v).ToString()) }
        }
        $pos += $len
    }
    return ,$out.ToArray()
}

# ---------- 한글(hwp) ----------
function Read-HwpSectionText {
    param([byte[]]$D)
    $sb = New-Object System.Text.StringBuilder
    $pos = 0
    while ($pos + 4 -le $D.Length) {
        $h = [BitConverter]::ToUInt32($D, $pos); $pos += 4
        $tag = $h -band 0x3FF
        $size = [int](($h -shr 20) -band 0xFFF)
        if ($size -eq 0xFFF) {
            if ($pos + 4 -gt $D.Length) { break }
            $size = [BitConverter]::ToInt32($D, $pos); $pos += 4
        }
        if ($size -lt 0 -or $pos + $size -gt $D.Length) { break }
        if ($tag -eq 67) {
            $i = $pos; $end = $pos + $size
            while ($i + 1 -lt $end) {
                $ch = [BitConverter]::ToUInt16($D, $i)
                if ($ch -ge 32) { [void]$sb.Append([char]$ch); $i += 2 }
                elseif ($ch -eq 9) { [void]$sb.Append("`t"); $i += 16 }
                elseif ($ch -eq 0 -or $ch -eq 10 -or $ch -eq 13 -or ($ch -ge 24 -and $ch -le 31)) {
                    if ($ch -eq 10) { [void]$sb.Append(' ') }
                    $i += 2
                }
                else { $i += 16 }
            }
            [void]$sb.Append("`n")
        }
        $pos += $size
    }
    return $sb.ToString()
}

function Read-Hwp {
    param([hashtable]$Streams)
    $header = $Streams['FileHeader']
    if ($null -eq $header -or $header.Length -lt 40) { throw '한글 파일 구조를 읽지 못함' }
    $flags = [BitConverter]::ToUInt32($header, 36)
    if ($flags -band 2) { throw '암호가 걸린 한글 파일' }
    $compressed = [bool]($flags -band 1)
    $lines = New-Object System.Collections.Generic.List[string]
    $keys = @($Streams.Keys | Where-Object { $_ -match '^BodyText/Section\d+$' } | Sort-Object { [int]($_ -replace '\D', '') })
    foreach ($k in $keys) {
        $data = $Streams[$k]
        if ($compressed) {
            $in = New-Object System.IO.MemoryStream(, $data)
            $df = New-Object System.IO.Compression.DeflateStream($in, [System.IO.Compression.CompressionMode]::Decompress)
            $out = New-Object System.IO.MemoryStream
            try { $df.CopyTo($out) } finally { $df.Dispose() }
            $data = $out.ToArray()
        }
        $lines.AddRange([string[]](Split-TextLines (Read-HwpSectionText $data)))
    }
    if ($lines.Count -eq 0 -and $Streams.ContainsKey('PrvText')) {
        $lines.AddRange([string[]](Split-TextLines ([System.Text.Encoding]::Unicode.GetString($Streams['PrvText']))))
        if ($keys.Count -eq 0) { throw '배포용 한글 문서라 본문을 읽지 못함(미리보기 글자만 있음)' }
    }
    return ,$lines.ToArray()
}

# ---------- 형식 판별 ----------
$script:ImageExts = @('.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tif', '.tiff', '.heic', '.jfif', '.webp')
$script:SkipExts = @{
    '.7z' = '압축 파일(풀어서 넣어 주세요)'; '.rar' = '압축 파일(풀어서 넣어 주세요)'; '.alz' = '압축 파일(풀어서 넣어 주세요)'
    '.egg' = '압축 파일(풀어서 넣어 주세요)'; '.gz' = '압축 파일(풀어서 넣어 주세요)'; '.tar' = '압축 파일(풀어서 넣어 주세요)'
    '.mp3' = '소리·영상 파일'; '.mp4' = '소리·영상 파일'; '.mov' = '소리·영상 파일'; '.avi' = '소리·영상 파일'; '.wav' = '소리·영상 파일'; '.m4a' = '소리·영상 파일'
    '.exe' = '프로그램 파일'; '.dll' = '프로그램 파일'; '.msi' = '프로그램 파일'
}

# 돌려주는 값: Kind = image | pdf | lines | skip,  Lines, Mode, Reason
function Get-FileContent {
    param([System.IO.FileInfo]$File)
    $ext = $File.Extension.ToLower()
    if ($script:ImageExts -contains $ext) { return @{ Kind = 'image' } }
    if ($ext -eq '.pdf') { return @{ Kind = 'pdf' } }
    if ($script:SkipExts.ContainsKey($ext)) { return @{ Kind = 'skip'; Reason = $script:SkipExts[$ext] } }
    if ($File.Length -eq 0) { return @{ Kind = 'lines'; Lines = @(); Mode = 'doc' } }
    if ($File.Length -gt 300MB) { return @{ Kind = 'skip'; Reason = '파일이 너무 큼(300MB 초과)' } }

    $bytes = [System.IO.File]::ReadAllBytes($File.FullName)
    if ($bytes.Length -ge 4 -and $bytes[0] -eq 0x25 -and $bytes[1] -eq 0x50 -and $bytes[2] -eq 0x44 -and $bytes[3] -eq 0x46) { return @{ Kind = 'pdf' } }
    if ($bytes.Length -ge 4 -and $bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B -and $bytes[2] -eq 0x03 -and $bytes[3] -eq 0x04) {
        return @{ Kind = 'lines'; Lines = (Read-ZipDoc -Path $File.FullName -Ext $ext); Mode = 'doc' }
    }
    if ($bytes.Length -ge 8 -and $bytes[0] -eq 0xD0 -and $bytes[1] -eq 0xCF -and $bytes[2] -eq 0x11 -and $bytes[3] -eq 0xE0) {
        $streams = Read-CfbStreams $bytes
        if ($streams.ContainsKey('EncryptedPackage') -or $streams.ContainsKey('EncryptionInfo')) { return @{ Kind = 'skip'; Reason = '암호가 걸린 파일' } }
        if ($streams.ContainsKey('FileHeader') -and (@($streams.Keys | Where-Object { $_ -match '^(BodyText|ViewText)/' }).Count -gt 0 -or $ext -eq '.hwp')) {
            return @{ Kind = 'lines'; Lines = (Read-Hwp $streams); Mode = 'doc' }
        }
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.AddRange([string[]](Read-RawScan $bytes))
        foreach ($k in @('Workbook', 'Book')) {
            if ($streams.ContainsKey($k)) { $lines.AddRange([string[]](Read-XlsNumbers $streams[$k])) }
        }
        return @{ Kind = 'lines'; Lines = $lines.ToArray(); Mode = 'doc' }
    }
    if (Test-LooksLikeText $bytes) {
        $text = Convert-BytesToText $bytes
        if ($ext -match '^\.(xml|html?|hml)$') { return @{ Kind = 'lines'; Lines = (Convert-XmlToLines $text); Mode = 'doc' } }
        return @{ Kind = 'lines'; Lines = (Split-TextLines $text); Mode = 'doc' }
    }
    return @{ Kind = 'lines'; Lines = (Read-RawScan $bytes); Mode = 'doc' }
}
