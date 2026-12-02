# 엑셀 프로그램 없이 xlsx 파일을 읽는다. 모든 칸을 글자로 읽는다. (주민번호 앞의 0 등을 보존)
# 반환: 시트 목록. 각 시트 = @{ Name; Headers(첫 줄); Rows(둘째 줄부터, 칸 값 배열의 목록) }

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-ZipEntryText {
    param($Zip, [string]$Name)
    $entry = $Zip.GetEntry($Name)
    if ($null -eq $entry) { return $null }
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
}

function Get-ColumnIndexFromRef {
    param([string]$Ref)   # 예: "AB12" -> 27 (0부터)
    $letters = ($Ref -replace '[0-9]', '').ToUpper()
    $n = 0
    foreach ($ch in $letters.ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
    return $n - 1
}

# <si> 또는 <is> 안의 글자를 모두 이어 붙인다. (서식이 섞인 글자는 <r><t> 여러 개로 나뉨, 윗첨자 발음 <rPh>는 뺀다)
function Get-InlineText {
    param($Node, $Ns)
    if ($null -eq $Node) { return '' }
    $sb = New-Object System.Text.StringBuilder
    foreach ($t in $Node.SelectNodes('.//x:t[not(ancestor::x:rPh)]', $Ns)) { [void]$sb.Append($t.InnerText) }
    return $sb.ToString()
}

function Read-Xlsx {
    param([string]$Path)
    $mainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
        try {
            # 공유 문자열
            $shared = New-Object System.Collections.Generic.List[string]
            $ssText = Read-ZipEntryText $zip 'xl/sharedStrings.xml'
            if ($ssText) {
                $ssXml = New-Object System.Xml.XmlDocument
                $ssXml.LoadXml($ssText)
                $ns = New-Object System.Xml.XmlNamespaceManager($ssXml.NameTable)
                $ns.AddNamespace('x', $mainNs)
                foreach ($si in $ssXml.SelectNodes('/x:sst/x:si', $ns)) { $shared.Add((Get-InlineText $si $ns)) }
            }

            # 시트 이름과 파일 위치
            $wbXml = New-Object System.Xml.XmlDocument
            $wbXml.LoadXml((Read-ZipEntryText $zip 'xl/workbook.xml'))
            $wbNs = New-Object System.Xml.XmlNamespaceManager($wbXml.NameTable)
            $wbNs.AddNamespace('x', $mainNs)
            $relXml = New-Object System.Xml.XmlDocument
            $relXml.LoadXml((Read-ZipEntryText $zip 'xl/_rels/workbook.xml.rels'))
            $targets = @{}
            foreach ($rel in $relXml.DocumentElement.ChildNodes) {
                if ($rel.LocalName -ne 'Relationship') { continue }
                $t = $rel.GetAttribute('Target')
                if ($t.StartsWith('/')) { $t = $t.TrimStart('/') } else { $t = 'xl/' + $t }
                $targets[$rel.GetAttribute('Id')] = $t
            }

            $sheets = New-Object System.Collections.Generic.List[object]
            foreach ($s in $wbXml.SelectNodes('/x:workbook/x:sheets/x:sheet', $wbNs)) {
                $rid = $s.GetAttribute('id', $relNs)
                $sheetPath = $targets[$rid]
                $text = Read-ZipEntryText $zip $sheetPath
                if (-not $text) { continue }
                $sx = New-Object System.Xml.XmlDocument
                $sx.LoadXml($text)
                $ns = New-Object System.Xml.XmlNamespaceManager($sx.NameTable)
                $ns.AddNamespace('x', $mainNs)

                $rows = New-Object System.Collections.Generic.List[object]
                $maxCol = -1
                $rowIndex = 0
                foreach ($rowNode in $sx.SelectNodes('/x:worksheet/x:sheetData/x:row', $ns)) {
                    # 비어 있는 줄을 건너뛰지 않도록 줄 번호(r)를 따른다
                    $rAttr = $rowNode.GetAttribute('r')
                    if ($rAttr -ne '') { $rowIndex = [int]$rAttr } else { $rowIndex++ }
                    while ($rows.Count -lt $rowIndex - 1) { $rows.Add(@{}) }
                    $cells = @{}
                    $col = -1
                    foreach ($c in $rowNode.SelectNodes('x:c', $ns)) {
                        $ref = $c.GetAttribute('r')
                        if ($ref -ne '') { $col = Get-ColumnIndexFromRef $ref } else { $col++ }
                        $type = $c.GetAttribute('t')
                        $v = ''
                        if ($type -eq 'inlineStr') {
                            $v = Get-InlineText ($c.SelectSingleNode('x:is', $ns)) $ns
                        } else {
                            $vNode = $c.SelectSingleNode('x:v', $ns)
                            if ($null -ne $vNode) {
                                $v = $vNode.InnerText
                                if ($type -eq 's') { $v = $shared[[int]$v] }
                            }
                        }
                        if ($v -ne '') { $cells[$col] = $v; if ($col -gt $maxCol) { $maxCol = $col } }
                    }
                    $rows.Add($cells)
                }

                if ($rows.Count -eq 0) { continue }
                $width = $maxCol + 1
                $toArray = {
                    param($h)
                    $a = New-Object string[] $width
                    for ($i = 0; $i -lt $width; $i++) { if ($h.ContainsKey($i)) { $a[$i] = $h[$i] } else { $a[$i] = '' } }
                    , $a
                }
                $headers = & $toArray $rows[0]
                $data = New-Object System.Collections.Generic.List[object]
                for ($i = 1; $i -lt $rows.Count; $i++) { $data.Add((& $toArray $rows[$i])) }
                $sheets.Add(@{ Name = $s.GetAttribute('name'); Headers = $headers; Rows = $data })
            }
            return , $sheets
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}
