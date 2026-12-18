$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$pkg = Join-Path $env:TEMP "novabill-pdfsharp.zip"
Invoke-WebRequest -UseBasicParsing "https://api.nuget.org/v3-flatcontainer/pdfsharp/1.50.5147/pdfsharp.1.50.5147.nupkg" -OutFile $pkg
if ((Get-FileHash $pkg).Hash -ne "23b2db22069c7bcd8849a1b48345cf2a3a6485592cacc4efb5d217e9c83141a1") { throw "PDFsharp package checksum mismatch" }
Expand-Archive $pkg -DestinationPath .\packages\PDFsharp -Force
Copy-Item .\packages\PDFsharp\lib\net20\PdfSharp.dll . -Force
$qr = Join-Path $env:TEMP "novabill-qrcoder.zip"
Invoke-WebRequest -UseBasicParsing "https://api.nuget.org/v3-flatcontainer/qrcoder/1.4.3/qrcoder.1.4.3.nupkg" -OutFile $qr
if ((Get-FileHash $qr).Hash -ne "8ade16246255ae99986fc60b9532de52b4db196f00166dab5ec916ecdbc2b4c2") { throw "QRCoder package checksum mismatch" }
Expand-Archive $qr -DestinationPath .\packages\QRCoder -Force
Copy-Item .\packages\QRCoder\lib\net40\QRCoder.dll . -Force
& "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe" /target:winexe /out:NovaBill.exe /r:System.Data.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Web.Extensions.dll /r:QRCoder.dll /r:PdfSharp.dll NovaBill.cs
if ($LASTEXITCODE) { throw "Compilation failed" }
& "${env:ProgramFiles(x86)}\NSIS\makensis.exe" Setup.nsi
if ($LASTEXITCODE) { throw "Installer failed" }
