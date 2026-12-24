param([string]$Sdk, [switch]$Test, [switch]$WebViewTest)
$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$vs = Join-Path ([Environment]::GetFolderPath('ProgramFilesX86')) 'Microsoft Visual Studio\2022'
$csc = Get-ChildItem "$vs\*\MSBuild\Current\Bin\Roslyn\csc.exe" | Select-Object -First 1 -ExpandProperty FullName
if (!$csc) { $csc = (Get-Command csc.exe).Source }
$version = '1.0.2365.46'
if (!$Sdk) {
    $Sdk = "$env:USERPROFILE\.nuget\packages\microsoft.web.webview2\$version"
    if (!(Test-Path -LiteralPath $Sdk)) {
        $Sdk = "$env:ProgramFiles\Microsoft Office\root\Office16\ADDINS\Microsoft Power Query for Excel Integrated\bin"
    }
}
if (Test-Path -LiteralPath "$Sdk\lib\net462\Microsoft.Web.WebView2.WinForms.dll") {
    $managed = "$Sdk\lib\net462"
    $loader = "$Sdk\runtimes\win-x64\native\WebView2Loader.dll"
} else {
    $managed = $Sdk
    $loader = "$Sdk\WebView2Loader.dll"
}
$out = if ($Test) { 'build\tests' } else { 'release\v2' }
New-Item -ItemType Directory -Force -Path $out | Out-Null
$assembly = @('Microsoft.Web.WebView2.Core.dll', 'Microsoft.Web.WebView2.WinForms.dll')
foreach ($source in @("$managed\$($assembly[0])", "$managed\$($assembly[1])", $loader)) {
    if (!(Test-Path -LiteralPath $source)) { throw "Install Microsoft.Web.WebView2 $version and pass its root with -Sdk" }
    Copy-Item -LiteralPath $source -Destination $out -Force
}
Add-Type -AssemblyName System.Drawing
$bmp = [Drawing.Bitmap]::new(64,64)
$graphics = [Drawing.Graphics]::FromImage($bmp)
$graphics.SmoothingMode = 'AntiAlias'
$brush = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(0,111,99))
$graphics.FillEllipse($brush,1,1,62,62)
$pen = [Drawing.Pen]::new([Drawing.Color]::White,4)
$pen.StartCap = $pen.EndCap = 'Round'
foreach ($radius in @(24,16,8)) { $graphics.DrawArc($pen,32-$radius,44-$radius,2*$radius,2*$radius,224,92) }
$graphics.FillEllipse([Drawing.Brushes]::White,29,42,6,6)
$icon = [Drawing.Icon]::FromHandle($bmp.GetHicon())
New-Item -ItemType Directory -Force -Path build | Out-Null
$stream = [IO.File]::Create("$PSScriptRoot\build\app.ico")
try { $icon.Save($stream) } finally {
    $stream.Dispose()
    $icon.Dispose()
    $graphics.Dispose()
    $bmp.Dispose()
    $pen.Dispose()
    $brush.Dispose()
}
$exe = "$out\NWAFUAutoLogin.exe"
$options = @('/nologo','/codepage:65001','/langversion:latest','/deterministic','/optimize+','/platform:x64',
    '/target:winexe','/win32icon:build\app.ico',"/out:$exe",'/r:System.Web.Extensions.dll','/r:System.Net.Http.dll',
    "/r:$out\$($assembly[0])","/r:$out\$($assembly[1])",'src\*.cs')
if ($Test) { $options += @('/define:TEST','/main:Campus.Tests','tests\*.cs') }
& $csc @options
if ($LASTEXITCODE) { throw 'Compilation failed' }
if ($Test) {
    $mode = if ($WebViewTest) { '--webview' } else { '--offline' }
    $run = Start-Process -FilePath "$PSScriptRoot\$exe" -ArgumentList $mode -WindowStyle Hidden -PassThru
    $log = "$PSScriptRoot\$out\results-$($run.Id).log"
    if (!$run.WaitForExit(60000)) { $run.Kill(); Get-Content $log; throw 'Tests timed out' }
    Get-Content -LiteralPath $log
    if ($run.ExitCode) { throw 'Tests failed' }
    & node tests\portal.test.js
    if ($LASTEXITCODE) { throw 'Portal tests failed' }
} else {
    $files = @($exe, "$out\$($assembly[0])", "$out\$($assembly[1])", "$out\WebView2Loader.dll")
    Compress-Archive -LiteralPath $files -DestinationPath 'release\NWAFUAutoLogin-v2-win64.zip' -Force
    Get-Item -LiteralPath $files | Select-Object Name, Length
}
