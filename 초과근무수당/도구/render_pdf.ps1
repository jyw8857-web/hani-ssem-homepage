# 윈도우 내장 PDF 엔진으로 PDF 각 쪽을 PNG로 저장
# 사용: powershell -ExecutionPolicy Bypass -File render_pdf.ps1 입력.pdf 출력폴더 [가로픽셀=2480]
param([string]$pdf, [string]$outDir, [int]$width = 2480)
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null
[Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
[Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime] | Out-Null

$m = [System.WindowsRuntimeSystemExtensions].GetMethods()
$asTaskT = $m | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
$asTaskA = $m | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
function Await($op, [Type]$t) { $task = $asTaskT.MakeGenericMethod($t).Invoke($null, @($op)); $task.Wait(); $task.Result }
function AwaitA($op) { $task = $asTaskA.Invoke($null, @($op)); $task.Wait() }

New-Item -ItemType Directory -Force $outDir | Out-Null
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync((Resolve-Path $pdf).Path)) ([Windows.Storage.StorageFile])
$doc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
for ($i = 0; $i -lt $doc.PageCount; $i++) {
    $page = $doc.GetPage($i)
    $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
    $opt.DestinationWidth = $width
    $opt.DestinationHeight = [uint32]([math]::Round($width * $page.Size.Height / $page.Size.Width))
    $mem = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    AwaitA ($page.RenderToStreamAsync($mem, $opt))
    $net = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($mem.GetInputStreamAt(0))
    $fs = [System.IO.File]::Create((Join-Path $outDir ("p{0}.png" -f ($i + 1))))
    $net.CopyTo($fs); $fs.Close(); $net.Close(); $mem.Dispose(); $page.Dispose()
}
Write-Output $doc.PageCount
