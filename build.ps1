# Build script for Label Print Manager (C# WinForms, .NET Framework 4.x, x86)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) { $csc = 'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe' }
if (-not (Test-Path $csc)) { throw 'csc.exe (.NET Framework 4.x) not found' }
$outDir = Join-Path $root 'bin'
New-Item -ItemType Directory -Path $outDir -Force | Out-Null
$sources = Get-ChildItem (Join-Path $root 'src\LabelTool') -Filter '*.cs' | ForEach-Object { $_.FullName }
$argsList = @('/nologo','/codepage:65001','/target:winexe','/platform:x86',
  ('/out:' + (Join-Path $outDir 'LabelToolManager.exe')),
  ('/win32icon:' + (Join-Path $root 'src\icon.ico')),
  ('/resource:' + (Join-Path $root 'src\icon.ico') + ',LabelTool.AppIcon.ico'),
  ('/resource:' + (Join-Path $root 'src\keys\publicKey.xml') + ',LabelTool.PublicKey.xml'),
  ('/resource:' + (Join-Path $root 'src\contact_qr.png') + ',LabelTool.ContactQr.png'),
  ('/resource:' + (Join-Path $root 'src\lang\zh-CN.txt') + ',LabelTool.lang.zh-CN.txt'),
  ('/resource:' + (Join-Path $root 'src\lang\en-US.txt') + ',LabelTool.lang.en-US.txt'),
  ('/resource:' + (Join-Path $root 'src\lang\legacy-en.txt') + ',LabelTool.lang.legacy-en.txt'),
  '/r:System.dll','/r:System.Core.dll','/r:System.Drawing.dll','/r:System.Windows.Forms.dll',
  '/r:System.Xml.dll','/r:System.Management.dll','/r:System.Xml.Linq.dll',
  '/r:System.IO.Compression.dll','/r:System.IO.Compression.FileSystem.dll','/r:System.Security.dll')
foreach ($n in @('NPOI.dll','NPOI.OOXML.dll','NPOI.OpenXml4Net.dll','NPOI.OpenXmlFormats.dll','ICSharpCode.SharpZipLib.dll','PdfiumViewer.dll','PdfSharp.dll')) {
  $argsList += ('/r:' + (Join-Path $root ('lib\' + $n)))
}
$argsList += $sources
& $csc @argsList
if ($LASTEXITCODE -ne 0) { throw "compile failed ($LASTEXITCODE)" }
foreach ($n in @('NPOI.dll','NPOI.OOXML.dll','NPOI.OpenXml4Net.dll','NPOI.OpenXmlFormats.dll','ICSharpCode.SharpZipLib.dll','PdfiumViewer.dll','PdfSharp.dll','pdfium.dll')) {
  Copy-Item (Join-Path $root ('lib\' + $n)) (Join-Path $outDir $n) -Force
}
Copy-Item (Join-Path $root 'src\BarTenderBridge.vbs') (Join-Path $outDir 'BarTenderBridge.vbs') -Force
Write-Host ('build ok -> ' + (Join-Path $outDir 'LabelToolManager.exe'))