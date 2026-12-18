$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$pkg = Join-Path $env:TEMP "novabill-pdfsharp.zip"
Invoke-WebRequest -UseBasicParsing "https://api.nuget.org/v3-flatcontainer/pdfsharp/1.50.5147/pdfsharp.1.50.5147.nupkg" -OutFile $pkg
if ((Get-FileHash $pkg).Hash -ne "23b2db22069c7bcd8849a1b48345cf2a3a6485592cacc4efb5d217e9c83141a1") { throw "PDFsharp package checksum mismatch" }
Expand-Archive $pkg -DestinationPath .\packages\PDFsharp -Force
Copy-Item .\packages\PDFsharp\lib\net20\PdfSharp.dll . -Force
& "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe" /target:winexe /out:NovaBill.exe /r:System.Data.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Web.Extensions.dll /r:PdfSharp.dll NovaBill.cs
if ($LASTEXITCODE) { throw "Compilation failed" }
& "${env:ProgramFiles(x86)}\NSIS\makensis.exe" Setup.nsi
if ($LASTEXITCODE) { throw "Installer failed" }
