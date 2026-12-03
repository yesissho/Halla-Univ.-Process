# 폴더 안의 모든 파일을 읽어 주민등록번호·계좌번호·사업자등록번호가 있는 것만 엑셀로 정리한다.
# 모든 처리는 이 PC 안에서만 하며, 인터넷으로 아무것도 보내지 않는다.
param([string]$Folder)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'parse_rules.ps1')
. (Join-Path $PSScriptRoot 'text_readers.ps1')
. (Join-Path $PSScriptRoot 'xlsx_writer.ps1')

# ---------- 폴더 경로 받기 (붙여넣기) ----------
function Format-FolderInput {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    return $Text.Trim().Trim('"', "'").Trim()
}
$Folder = Format-FolderInput $Folder
while ($true) {
    if ($Folder -ne '') {
        if (Test-Path -LiteralPath $Folder -PathType Container) { break }
        if (Test-Path -LiteralPath $Folder -PathType Leaf) { Write-Host '파일이 아니라 폴더 경로를 넣어 주세요.' }
        else { Write-Host "폴더를 찾을 수 없습니다: $Folder" }
        Write-Host ''
    }
    Write-Host '검사할 폴더 경로를 붙여넣고 Enter를 누르세요. (하위 폴더도 함께 검사합니다)'
    Write-Host '  붙여넣기: Ctrl+V 또는 마우스 오른쪽 버튼 / 그만두려면 아무것도 넣지 않고 Enter'
    $Folder = Format-FolderInput (Read-Host '경로')
    if ($Folder -eq '') { Write-Host '취소했습니다.'; exit 0 }
}
$Folder = (Get-Item -LiteralPath $Folder).FullName

# ---------- Windows 내장 글자 인식 준비 (사진·PDF용) ----------
$script:ocrReady = $false
$script:ocrProblem = ''
try {
    if ($PSVersionTable.PSVersion.Major -ge 6) { throw 'run.bat으로 실행해야 사진·PDF를 읽을 수 있음' }
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapTransform, Windows.Graphics, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics, ContentType = WindowsRuntime]
    $null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]

    $asTaskMethods = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
    $script:asTaskOp = ($asTaskMethods | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
    $script:asTaskAction = ($asTaskMethods | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' })[0]

    $lang = New-Object Windows.Globalization.Language 'ko'
    if (-not [Windows.Media.Ocr.OcrEngine]::IsLanguageSupported($lang)) { throw '한국어 글자 인식 기능이 설치되어 있지 않음' }
    $script:engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
    $script:maxDim = [Windows.Media.Ocr.OcrEngine]::MaxImageDimension
    $script:ocrReady = $true
} catch {
    $script:ocrProblem = $_.Exception.Message
    Write-Host "사진·PDF 글자 인식을 쓸 수 없습니다: $($script:ocrProblem)"
    Write-Host '한국어 인식 기능은 관리자 PowerShell에서 아래 명령으로 설치할 수 있습니다.'
    Write-Host '  Add-WindowsCapability -Online -Name "Language.OCR~~~ko-KR~0.0.1.0"'
    Write-Host '사진·PDF를 뺀 나머지 파일만 검사합니다.'
    Write-Host ''
}

function Await {
    param($Operation, [Type]$ResultType)
    $task = $script:asTaskOp.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    $null = $task.Wait(-1)
    return $task.Result
}
function AwaitAction {
    param($Action)
    $task = $script:asTaskAction.Invoke($null, @($Action))
    $null = $task.Wait(-1)
}

# ---------- 사진을 돌리고 색을 보정하는 도우미 ----------
# 세로로 찍힌 사진은 돌리고, 파란 바탕처럼 글자가 잘 안 보이는 사진은 한 가지 색 채널만 뽑아 대비를 키운다.
$script:drawReady = $false
$script:drawProblem = ''
$script:rotProblem = ''
try {
    Add-Type -AssemblyName System.Drawing
    Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
public static class OcrPixel
{
    // bgra: 파랑·초록·빨강·알파 순서의 4바이트 픽셀. mode 1 = 회색, 2 = 빨강 채널, 3 = 파랑 채널
    public static byte[] Transform(byte[] bgra, int mode)
    {
        int n = bgra.Length / 4;
        byte[] g = new byte[n];
        int[] hist = new int[256];
        for (int i = 0; i < n; i++)
        {
            int b = bgra[i * 4], gr = bgra[i * 4 + 1], r = bgra[i * 4 + 2];
            int v;
            if (mode == 2) v = r;
            else if (mode == 3) v = b;
            else v = (r * 299 + gr * 587 + b * 114) / 1000;
            g[i] = (byte)v;
            hist[v]++;
        }
        int lo = 0, hi = 255, acc = 0, cut = n / 50;
        for (int i = 0; i < 256; i++) { acc += hist[i]; if (acc > cut) { lo = i; break; } }
        acc = 0;
        for (int i = 255; i >= 0; i--) { acc += hist[i]; if (acc > cut) { hi = i; break; } }
        if (hi <= lo) { lo = 0; hi = 255; }
        byte[] map = new byte[256];
        for (int i = 0; i < 256; i++)
        {
            int v = (i - lo) * 255 / (hi - lo);
            if (v < 0) v = 0;
            if (v > 255) v = 255;
            map[i] = (byte)v;
        }
        byte[] o = new byte[bgra.Length];
        for (int i = 0; i < n; i++)
        {
            byte v = map[g[i]];
            o[i * 4] = v; o[i * 4 + 1] = v; o[i * 4 + 2] = v; o[i * 4 + 3] = 255;
        }
        return o;
    }

    // src 사진을 rot(0=그대로, 1=90도, 2=180도, 3=270도)만큼 돌리고 mode로 색을 바꿔 dst(PNG)에 저장한다.
    // 돌린 뒤 세로 방향으로 y0~y1(0~100 퍼센트) 구간만 잘라 scale배로 키울 수 있다. (작은 글자를 읽기 위한 확대)
    public static void MakeVariant(string src, string dst, int rot, int mode, int y0, int y1, double scale)
    {
        using (Bitmap orig = new Bitmap(src))
        using (Bitmap bmp = new Bitmap(orig.Width, orig.Height, PixelFormat.Format32bppArgb))
        {
            using (Graphics gr = Graphics.FromImage(bmp))
            {
                gr.Clear(Color.White);
                gr.DrawImage(orig, 0, 0, orig.Width, orig.Height);
            }
            if (rot == 1) bmp.RotateFlip(RotateFlipType.Rotate90FlipNone);
            else if (rot == 2) bmp.RotateFlip(RotateFlipType.Rotate180FlipNone);
            else if (rot == 3) bmp.RotateFlip(RotateFlipType.Rotate270FlipNone);
            if (mode > 0)
            {
                Rectangle rect = new Rectangle(0, 0, bmp.Width, bmp.Height);
                BitmapData bd = bmp.LockBits(rect, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
                int len = Math.Abs(bd.Stride) * bd.Height;
                byte[] buf = new byte[len];
                Marshal.Copy(bd.Scan0, buf, 0, len);
                byte[] o = Transform(buf, mode);
                Marshal.Copy(o, 0, bd.Scan0, len);
                bmp.UnlockBits(bd);
            }
            if (y0 <= 0 && y1 >= 100 && scale == 1.0)
            {
                bmp.Save(dst, ImageFormat.Png);
                return;
            }
            int top = bmp.Height * y0 / 100;
            int bottom = bmp.Height * y1 / 100;
            int ch = bottom - top;
            double sc = scale;
            double longest = Math.Max(bmp.Width, ch);
            if (longest * sc > 9000) sc = 9000.0 / longest;
            int nw = (int)(bmp.Width * sc), nh = (int)(ch * sc);
            using (Bitmap outBmp = new Bitmap(nw, nh, PixelFormat.Format32bppArgb))
            {
                using (Graphics g2 = Graphics.FromImage(outBmp))
                {
                    g2.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    g2.Clear(Color.White);
                    g2.DrawImage(bmp, new Rectangle(0, 0, nw, nh), new Rectangle(0, top, bmp.Width, ch), GraphicsUnit.Pixel);
                }
                outBmp.Save(dst, ImageFormat.Png);
            }
        }
    }
}
"@
    $script:drawReady = $true
} catch { $script:drawProblem = $_.Exception.Message }

# 임시 폴더: 돌리거나 보정한 사진, PDF 쪽 그림을 잠깐 두는 곳. 쓰고 나면 바로 지우고, 끝날 때 폴더째 지운다.
$script:tempDir = Join-Path ([System.IO.Path]::GetTempPath()) ('pii_scan_' + [Guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $script:tempDir -Force
function New-TempPng { return (Join-Path $script:tempDir ([Guid]::NewGuid().ToString('N') + '.png')) }
function Remove-TempFile { param([string]$Path) try { if ($Path -and (Test-Path -LiteralPath $Path)) { Remove-Item -LiteralPath $Path -Force } } catch { } }

# 사진 파일 하나를 있는 그대로 읽는다.
function Read-ImagePath {
    param([string]$Path, [int]$Rot = 0)
    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    try {
        $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $w = [double]$decoder.PixelWidth
        $h = [double]$decoder.PixelHeight
        $script:lastSize = @([int]$w, [int]$h)
        $big = [Math]::Max($w, $h)
        $scale = 1.0
        if ($big -lt 2400) { $scale = [Math]::Min(3.0, 2400 / $big) }      # 작은 사진은 키워서 인식률을 높인다
        if ($big * $scale -gt $script:maxDim) { $scale = $script:maxDim / $big }
        $transform = New-Object Windows.Graphics.Imaging.BitmapTransform
        $transform.ScaledWidth = [uint32][Math]::Floor($w * $scale)
        $transform.ScaledHeight = [uint32][Math]::Floor($h * $scale)
        $transform.InterpolationMode = [Windows.Graphics.Imaging.BitmapInterpolationMode]::Fant
        if ($Rot -ne 0) { $transform.Rotation = [Windows.Graphics.Imaging.BitmapRotation]$Rot }      # 1 = 90도, 2 = 180도, 3 = 270도
        $bitmap = Await ($decoder.GetSoftwareBitmapAsync(
                [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
                [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied,
                $transform,
                [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation,
                [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage)) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $result = Await ($script:engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $lines = @($result.Lines | ForEach-Object { $_.Text })
        $bitmap.Dispose()
        return ,$lines
    } finally { $stream.Dispose() }
}

$script:RotationNames = @('회전 없음', '시계 방향 90도', '180도', '시계 방향 270도')
$script:VariantNames = @('원본 색', '회색 보정', '빨강 채널 보정', '파랑 채널 보정')

# 사진 한 장(또는 PDF 한 쪽 그림)을 읽는다.
#  1) 있는 그대로 읽는다.
#  2) 주민번호·계좌번호가 제대로 안 나오면 90도·270도·180도로 돌려 읽는다. (세로로 된 파일)
#  3) 그래도 안 나오면 색을 보정해 읽는다. (파란 바탕 등)
#  4) 계좌번호가 아직 없으면, 통장만 옆으로 누워 있거나 글자가 작은 경우를 위해
#     돌려 읽은 결과와 위·아래 절반을 2배로 키워 읽은 결과에서 계좌번호를 더 찾는다.
# 돌려주는 값: @{ Lines = 주된 결과; Extra = 계좌번호만 더 찾을 줄 묶음들 }
function Read-PageBest {
    param([string]$Path)
    $done = @{}
    $attempt = {
        param([int]$Rot, [int]$Variant, [int]$Y0 = 0, [int]$Y1 = 100, [double]$Scale = 1.0)
        $key = "$Rot/$Variant/$Y0/$Y1"
        if ($done.ContainsKey($key)) { return $done[$key] }
        $lines = $null
        $plain = ($Variant -eq 0 -and $Y0 -eq 0 -and $Y1 -eq 100)
        if ($plain) {
            # 돌리기만 하는 경우: Windows 글자 인식의 회전 기능을 먼저 쓰고, 안 되면 그림을 직접 돌린다.
            try { $lines = Read-ImagePath -Path $Path -Rot $Rot }
            catch { if ($Rot -eq 0) { throw }; if ($script:rotProblem -eq '') { $script:rotProblem = $_.Exception.Message } }
        }
        if ($null -eq $lines) {
            if (-not $script:drawReady) { return $null }
            $tmp = New-TempPng
            try {
                [OcrPixel]::MakeVariant($Path, $tmp, $Rot, $Variant, $Y0, $Y1, $Scale)
                $lines = Read-ImagePath -Path $tmp
            } catch {
                if ($script:drawProblem -eq '') { $script:drawProblem = $_.Exception.Message }
                return $null
            } finally { Remove-TempFile $tmp }
        }
        $q = Get-ReadQuality -Lines $lines
        $r = @{ Rot = $Rot; Variant = $Variant; Lines = $lines; Score = $q.Score; Good = $q.Good; Chars = $q.Chars; Acct = $q.Acct; ValidRrn = $q.ValidRrn; SawBank = $q.SawBank; SawId = $q.SawId }
        $done[$key] = $r
        return $r
    }
    $best = & $attempt 0 0
    $size = $script:lastSize
    if (-not $best.Good) {
        foreach ($rot in 1, 3, 2) {
            $r = & $attempt $rot 0
            if ($null -ne $r -and $r.Score -gt $best.Score) { $best = $r }
            if ($best.Good) { break }
        }
    }
    if (-not $best.Good) {
        $rots = @($best.Rot) + @(0, 1, 3, 2 | Where-Object { $_ -ne $best.Rot })
        :outer foreach ($rot in $rots) {
            foreach ($variant in 3, 1, 2) {
                $r = & $attempt $rot $variant
                if ($null -ne $r -and $r.Score -gt $best.Score) { $best = $r }
                if ($best.Good) { break outer }
            }
            if ($best.Chars -ge 20 -and $rot -eq $best.Rot) { break }      # 글자가 읽힌 방향이 있으면 그 방향에서만 보정한다
        }
    }
    # 계좌번호나 주민번호 중 하나가 아직 없으면, 그쪽 문서만 옆으로 누워 있거나 글자가 작은 경우를 찾아본다.
    # (바로 선 신분증 + 누운 통장, 바로 선 통장 + 누운 신분증 모두 해당)
    $extraAcct = @()
    $extraRrn = @()
    $needAcct = ($best.Acct -eq 0)
    $needRrn = ($best.ValidRrn -eq 0)
    if ($needAcct -or $needRrn) {
        foreach ($rot in 1, 3) { $null = & $attempt (($best.Rot + $rot) % 4) 0 }
        $null = & $attempt $best.Rot $best.Variant 0 58 2.0      # 위쪽 절반을 2배로
        $null = & $attempt $best.Rot $best.Variant 42 100 2.0    # 아래쪽 절반을 2배로
        if ($best.Variant -eq 0) {
            $null = & $attempt $best.Rot 3 0 58 2.0
            $null = & $attempt $best.Rot 3 42 100 2.0
        }
        foreach ($r in $done.Values) {
            if ($null -eq $r -or [object]::ReferenceEquals($r, $best)) { continue }
            if ($needAcct -and $r.Acct -gt 0) { $extraAcct += , @($r.Lines) }
            if ($needRrn -and $r.ValidRrn -gt 0) { $extraRrn += , @($r.Lines) }
        }
    }
    $sawBank = $false; $sawId = $false
    foreach ($r in $done.Values) { if ($null -ne $r) { if ($r.SawBank) { $sawBank = $true }; if ($r.SawId) { $sawId = $true } } }
    return @{
        Lines = $best.Lines; ExtraAcct = $extraAcct; ExtraRrn = $extraRrn
        Info = @{ W = $size[0]; H = $size[1]; SawBank = $sawBank; SawId = $sawId }
        How = ("{0} / {1}" -f $script:RotationNames[$best.Rot], $script:VariantNames[$best.Variant])
    }
}

# PDF 한 쪽을 그림 파일(PNG)로 바꾼다.
function Save-PdfPageImage {
    param($Page, [string]$Target, [int]$Width)
    [System.IO.File]::WriteAllBytes($Target, (New-Object byte[] 0))
    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Target)) ([Windows.Storage.StorageFile])
    $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::ReadWrite)) ([Windows.Storage.Streams.IRandomAccessStream])
    try {
        if ($Width -gt 0) {
            $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
            $opt.DestinationWidth = [uint32]$Width
            AwaitAction ($Page.RenderToStreamAsync($stream, $opt))
        } else {
            AwaitAction ($Page.RenderToStreamAsync($stream))
        }
        try { $null = Await ($stream.FlushAsync()) ([bool]) } catch { }
    } finally { $stream.Dispose() }
    if ((Get-Item -LiteralPath $Target).Length -lt 100) { throw '그림이 만들어지지 않음' }
}

$script:PdfPageLimit = 30
function Read-PdfFile {
    param([string]$Path)
    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    $pdf = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $all = @()
    $extraAll = @()
    $extraRrnAll = @()
    $infos = @()
    $problems = @()
    $total = [int]$pdf.PageCount
    $pages = [Math]::Min($total, $script:PdfPageLimit)
    for ($i = 0; $i -lt $pages; $i++) {
        $page = $pdf.GetPage([uint32]$i)
        $lines = @()
        $ok = $false
        # 쪽을 그림으로 바꿔서 읽는다. 크게(가로 3000) 그려 보고, 안 되면 2000, 그래도 안 되면 기본 크기로 그린다.
        foreach ($width in 3000, 2000, 0) {
            $tmp = New-TempPng
            try {
                Save-PdfPageImage -Page $page -Target $tmp -Width $width
                $pr = Read-PageBest -Path $tmp
                $lines = @($pr.Lines)
                foreach ($x in $pr.ExtraAcct) { $extraAll += , @($x) }
                foreach ($x in $pr.ExtraRrn) { $extraRrnAll += , @($x) }
                $infos += @{ W = $pr.Info.W; H = $pr.Info.H; SawBank = $pr.Info.SawBank; SawId = $pr.Info.SawId; Pdf = $true; RenderWidth = $width }
                $ok = $true
            } catch {
                $problems += ("{0}쪽(가로 {1}): {2}" -f ($i + 1), $width, $_.Exception.Message)
            } finally { Remove-TempFile $tmp }
            if ($ok) { break }
        }
        $all += , $lines
        $page.Dispose()
    }
    return @{ Pages = $all; Extra = $extraAll; ExtraRrn = $extraRrnAll; Infos = $infos; Truncated = ($total -gt $pages); Total = $total; Problems = $problems }
}

# ---------- 파일 검사 ----------
$files = @(Get-ChildItem -LiteralPath $Folder -File -Recurse | Where-Object {
        $_.Name -notmatch '^추출결과_\d{8}_\d{6}(_검사못함|_정보없음|_글자구조)?\.(xlsx|csv)$' -and $_.Name -notmatch '^~\$'
    } | Sort-Object FullName)
if ($files.Count -eq 0) { Write-Host '이 폴더에 파일이 없습니다.'; exit 0 }

$found = New-Object System.Collections.Generic.List[object]
$skipped = New-Object System.Collections.Generic.List[object]
$noInfo = New-Object System.Collections.Generic.List[object]     # 끝까지 읽었고 번호가 없다고 판단한 파일 (v3.1)
$hitFiles = 0
$n = 0
try {
    foreach ($f in $files) {
        $n++
        $rel = $f.FullName.Substring($Folder.Length).TrimStart('\', '/')
        Write-Host ("[{0}/{1}] {2}" -f $n, $files.Count, $rel)
        try {
            $content = Get-FileContent -File $f
            $mode = 'doc'; $lines = @(); $pagesRead = @(); $extraPages = @(); $extraRrnPages = @(); $infos = @(); $explained = $false
            if ($content.Kind -eq 'skip') {
                $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = $content.Reason }); continue
            }
            if ($content.Kind -eq 'image' -or $content.Kind -eq 'pdf') {
                if (-not $script:ocrReady) {
                    $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = '사진·PDF 글자 인식을 쓸 수 없음: ' + $script:ocrProblem }); continue
                }
                $mode = 'ocr'
                if ($content.Kind -eq 'image') {
                    $pr = Read-PageBest -Path $f.FullName
                    $pagesRead = @(, @($pr.Lines))
                    $extraPages = $pr.ExtraAcct
                    $extraRrnPages = $pr.ExtraRrn
                    $infos = @(@{ W = $pr.Info.W; H = $pr.Info.H; SawBank = $pr.Info.SawBank; SawId = $pr.Info.SawId; Pdf = $false; RenderWidth = 0 })
                } else {
                    $pdf = Read-PdfFile -Path $f.FullName
                    $pagesRead = $pdf.Pages
                    $extraPages = $pdf.Extra
                    $extraRrnPages = $pdf.ExtraRrn
                    $infos = $pdf.Infos
                    if ($pdf.Truncated) { $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = ("PDF {0}쪽 중 앞 {1}쪽만 검사함" -f $pdf.Total, $script:PdfPageLimit) }) }
                    if ($pdf.Problems.Count -gt 0) { $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = ('PDF 쪽을 그림으로 바꾸다 오류: ' + (($pdf.Problems | Select-Object -First 3) -join ' / ')) }) }
                    if ($pdf.Total -eq 0) { $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = 'PDF에 쪽이 없음' }) }
                }
                $lineTotal = 0
                foreach ($page in $pagesRead) { $lineTotal += @($page).Count }
                if ($lineTotal -eq 0) { $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = '글자를 한 줄도 읽지 못함(돌려 읽기·색 보정까지 해 봄) - 사진이 너무 흐리거나 작을 수 있음' }) }
                $hits = Find-OcrHits -Pages $pagesRead -FileName $f.Name -AcctOnlyPages $extraPages -RrnOnlyPages $extraRrnPages
                # 통장이나 신분증 글자는 보이는데 그 번호를 못 읽은 경우, 사유를 둘째 시트에 적는다.
                $gotAcct = (@($hits | Where-Object { $_.Kind -eq '계좌번호' }).Count -gt 0)
                $gotRrn = (@($hits | Where-Object { $_.Kind -eq '주민등록번호' }).Count -gt 0)
                $sawBank = (@($infos | Where-Object { $_.SawBank }).Count -gt 0)
                $sawId = (@($infos | Where-Object { $_.SawId }).Count -gt 0)
                $sizeText = ''
                if ($infos.Count -gt 0) {
                    $i0 = $infos[0]
                    if ($i0.Pdf) { $sizeText = ("PDF 쪽을 가로 {0} × 세로 {1} 픽셀 그림으로 바꿔 읽음. 스캔 원본이 흐리거나 해상도가 낮으면 글자가 읽히지 않으니 더 선명하게(300dpi 이상) 스캔한 원본이 필요함" -f $i0.W, $i0.H) }
                    elseif ([Math]::Max($i0.W, $i0.H) -lt 1700) { $sizeText = ("그림 크기가 가로 {0} × 세로 {1} 픽셀로 작아서 글자가 너무 작게 찍혀 있음. 키워도 읽히지 않으니 더 선명한 원본(긴 쪽 2,000픽셀 이상 또는 300dpi 스캔)이 필요함" -f $i0.W, $i0.H) }
                    else { $sizeText = ("그림 크기는 가로 {0} × 세로 {1} 픽셀. 글자가 흐리거나, 빛 반사·무늬에 가렸거나, 손글씨일 수 있음" -f $i0.W, $i0.H) }
                }
                if ($sawBank -and -not $gotAcct) {
                    $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = "통장·은행 관련 글자는 보이지만 계좌번호를 읽지 못함(돌려 읽기, 색 보정, 2배 확대까지 해 봄) - $sizeText. 계좌번호는 원본을 보고 직접 입력" })
                    $explained = $true
                }
                if ($sawId -and -not $gotRrn) {
                    $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = "신분증 글자는 보이지만 주민번호를 읽지 못함(돌려 읽기, 색 보정, 2배 확대까지 해 봄) - $sizeText. 주민번호는 원본을 보고 직접 입력" })
                    $explained = $true
                }
            } else {
                $lines = $content.Lines
                $hits = Find-Hits -Lines $lines -Mode 'doc' -FileName $f.Name
            }
            if ($hits.Count -eq 0) {
                # 못 읽었거나(검사하지 못한 파일 시트), 끝까지 읽었는데 번호가 없는 파일(정보가 없는 파일 시트)을 나눈다.
                if ($mode -eq 'ocr') {
                    if ($lineTotal -gt 0 -and -not $explained) {
                        $noInfo.Add([pscustomobject]@{ '소스 파일명' = $rel; '읽은 방식' = '사진·PDF 글자 인식'
                                '판단 근거' = ("글자 {0}줄을 읽었고, 통장·신분증 표시도 주민번호·계좌번호·사업자등록번호 모양의 번호도 없음. 글자 인식 결과이므로 중요한 파일은 원본을 한 번 확인" -f $lineTotal) })
                    }
                } else {
                    $docLines = @($lines | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count
                    if ($docLines -eq 0) {
                        $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = '문서에서 글자를 꺼내지 못함 - 그림만 붙여 넣은 문서이거나 비어 있을 수 있으니 원본을 직접 확인' })
                    } else {
                        $noInfo.Add([pscustomobject]@{ '소스 파일명' = $rel; '읽은 방식' = '문서 글자'
                                '판단 근거' = ("글자 {0}줄을 모두 읽었고 주민번호·계좌번호·사업자등록번호 모양의 번호가 없음 (문서 안에 그림으로 붙인 신분증·통장은 읽지 않음)" -f $docLines) })
                    }
                }
                continue
            }
            $hitFiles++
            foreach ($h in $hits) {
                $rrn = ''; $acct = ''; $biz = ''
                if ($h.Kind -eq '주민등록번호') { $rrn = $h.Value }
                elseif ($h.Kind -eq '사업자등록번호') { $biz = $h.Value }
                else { $acct = $h.Value }
                $found.Add([pscustomobject]@{
                        '소스 파일명' = $rel; '종류' = $h.Kind; '이름' = $h.Name; '주민등록번호' = $rrn
                        '은행' = $h.Bank; '계좌번호' = $acct; '사업자등록번호' = $biz; '확인필요' = $h.Check; '주변 글자' = $h.Context
                    })
            }
        } catch {
            $skipped.Add([pscustomobject]@{ '소스 파일명' = $rel; '사유' = '읽지 못함: ' + $_.Exception.Message })
        }
    }
} finally {
    try { Remove-Item -LiteralPath $script:tempDir -Recurse -Force } catch { }
}

# ---------- 엑셀 파일 하나로 저장 (엑셀 프로그램 없이 직접 만든다) ----------
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$h1 = @('소스 파일명', '종류', '이름', '주민등록번호', '은행', '계좌번호', '사업자등록번호', '확인필요', '주변 글자')
$h2 = @('소스 파일명', '사유')
$h3 = @('소스 파일명', '읽은 방식', '판단 근거')
$outPath = Join-Path $Folder ("추출결과_$stamp.xlsx")
try {
    Write-Xlsx -Path $outPath -Sheets @(
        @{ Name = '찾은 번호'; Headers = $h1; Rows = $found; Widths = @(34, 14, 14, 18, 14, 22, 16, 70, 50); Wrap = @('확인필요') },
        @{ Name = '검사하지 못한 파일'; Headers = $h2; Rows = $skipped; Widths = @(40, 100); Wrap = @() },
        @{ Name = '정보가 없는 파일'; Headers = $h3; Rows = $noInfo; Widths = @(40, 18, 100); Wrap = @('판단 근거') }
    )
} catch {
    Write-Host "엑셀 파일을 만들지 못해 CSV 파일로 저장합니다: $($_.Exception.Message)"
    $outPath = Join-Path $Folder ("추출결과_$stamp.csv")
    $found | Select-Object $h1 | Export-Csv -LiteralPath $outPath -NoTypeInformation -Encoding UTF8
    if ($skipped.Count -gt 0) {
        $skipped | Select-Object $h2 | Export-Csv -LiteralPath (Join-Path $Folder ("추출결과_${stamp}_검사못함.csv")) -NoTypeInformation -Encoding UTF8
    }
    if ($noInfo.Count -gt 0) {
        $noInfo | Select-Object $h3 | Export-Csv -LiteralPath (Join-Path $Folder ("추출결과_${stamp}_정보없음.csv")) -NoTypeInformation -Encoding UTF8
    }
}

Write-Host ''
Write-Host ("완료: 파일 {0}개를 검사했고, 그중 {1}개에서 번호 {2}건을 찾았습니다." -f $files.Count, $hitFiles, $found.Count)
if ($skipped.Count -gt 0) { Write-Host ("검사하지 못했거나 번호를 못 읽은 파일: {0}건 - 결과 파일의 둘째 시트를 확인하세요." -f $skipped.Count) }
if ($noInfo.Count -gt 0) { Write-Host ("끝까지 읽었고 번호가 없다고 판단한 파일: {0}개 - 결과 파일의 셋째 시트에 있습니다." -f $noInfo.Count) }
if ($script:ocrReady -and -not $script:drawReady) { Write-Host "참고: 사진 돌리기·색 보정 기능을 쓰지 못했습니다(있는 그대로만 읽음): $($script:drawProblem)" }
if ($script:rotProblem -ne '') { Write-Host "참고: Windows 글자 인식의 회전 기능을 쓰지 못해 그림을 직접 돌려 읽었습니다: $($script:rotProblem)" }
if ($script:ocrReady -and -not $script:drawReady) { } elseif ($script:drawProblem -ne '') { Write-Host "참고: 일부 사진은 돌리기·색 보정을 하지 못했습니다: $($script:drawProblem)" }
Write-Host "결과 파일: $outPath"
Write-Host '결과 파일에도 개인정보가 들어 있으니 원본과 같은 수준으로 관리하세요.'
