# 엑셀 프로그램 없이 xlsx 파일을 직접 만든다. (xlsx는 XML 파일 몇 개를 zip으로 묶은 것)

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function ConvertTo-XmlText {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    $t = $Text -replace '[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]', ''
    if ($t.Length -gt 32000) { $t = $t.Substring(0, 32000) }
    return [System.Security.SecurityElement]::Escape($t)
}

function Get-ColumnLetter {
    param([int]$Index)      # 0부터
    $s = ''
    $n = $Index + 1
    while ($n -gt 0) { $r = ($n - 1) % 26; $s = [char](65 + $r) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }
    return $s
}

function Get-SheetXml {
    param([string[]]$Headers, $Rows, [int[]]$Widths, [string[]]$Wrap)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>')
    for ($c = 0; $c -lt $Headers.Count; $c++) {
        $w = 20
        if ($Widths -and $c -lt $Widths.Count) { $w = $Widths[$c] }
        [void]$sb.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($c + 1), $w))
    }
    [void]$sb.Append('</cols><sheetData><row r="1">')
    for ($c = 0; $c -lt $Headers.Count; $c++) {
        [void]$sb.Append(('<c r="{0}1" s="1" t="inlineStr"><is><t xml:space="preserve">{1}</t></is></c>' -f (Get-ColumnLetter $c), (ConvertTo-XmlText $Headers[$c])))
    }
    [void]$sb.Append('</row>')
    $r = 1
    foreach ($row in $Rows) {
        $r++
        [void]$sb.Append(('<row r="{0}">' -f $r))
        for ($c = 0; $c -lt $Headers.Count; $c++) {
            $v = [string]$row.($Headers[$c])
            if ($v -eq '') { continue }
            $style = 0
            if ($Wrap -contains $Headers[$c]) { $style = 2 }
            [void]$sb.Append(('<c r="{0}{1}" s="{2}" t="inlineStr"><is><t xml:space="preserve">{3}</t></is></c>' -f (Get-ColumnLetter $c), $r, $style, (ConvertTo-XmlText $v)))
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append('</sheetData></worksheet>')
    return $sb.ToString()
}

# Sheets: @{ Name; Headers; Rows; Widths; Wrap } 의 목록. 모든 칸을 글자로 저장하므로 번호 앞의 0이 사라지지 않는다.
function Write-Xlsx {
    param([string]$Path, [object[]]$Sheets)
    $files = [ordered]@{}
    $ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    $wbSheets = ''
    $wbRels = ''
    for ($i = 0; $i -lt $Sheets.Count; $i++) {
        $k = $i + 1
        $ct += ('<Override PartName="/xl/worksheets/sheet{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' -f $k)
        $wbSheets += ('<sheet name="{0}" sheetId="{1}" r:id="rId{1}"/>' -f (ConvertTo-XmlText $Sheets[$i].Name), $k)
        $wbRels += ('<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{0}.xml"/>' -f $k)
        $files["xl/worksheets/sheet$k.xml"] = Get-SheetXml -Headers $Sheets[$i].Headers -Rows $Sheets[$i].Rows -Widths $Sheets[$i].Widths -Wrap $Sheets[$i].Wrap
    }
    $ct += '</Types>'
    $styleId = $Sheets.Count + 1
    $files['[Content_Types].xml'] = $ct
    $files['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    $files['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + $wbSheets + '</sheets></workbook>'
    $files['xl/_rels/workbook.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $wbRels + ('<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' -f $styleId) + '</Relationships>'
    # 서식 0 = 보통(위쪽 맞춤), 1 = 굵게(머리글), 2 = 줄 바꿈(확인필요 칸)
    $files['xl/styles.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="10"/><name val="맑은 고딕"/></font><font><b/><sz val="10"/><name val="맑은 고딕"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="top"/></xf><xf numFmtId="49" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'

    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::CreateNew)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            $utf8 = New-Object System.Text.UTF8Encoding($false)
            foreach ($name in $files.Keys) {
                $entry = $zip.CreateEntry($name)
                $es = $entry.Open()
                try { $bytes = $utf8.GetBytes([string]$files[$name]); $es.Write($bytes, 0, $bytes.Length) } finally { $es.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}
