# Build the add-in and its matching installer without registering either component.
$ErrorActionPreference = 'Stop'
$work = Join-Path $PSScriptRoot 'build'
$dist = Join-Path $PSScriptRoot 'dist'
New-Item -ItemType Directory -Path $work,$dist -Force | Out-Null
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$refs = @('GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll',
          'GAC_MSIL\Microsoft.Office.Interop.Excel\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.Excel.dll',
          'GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll')
$argsPia = foreach($relative in $refs) {
    $path = Join-Path (Join-Path $env:WINDIR 'assembly') $relative
    if (!(Test-Path -LiteralPath $path)) { throw "Missing Office interop assembly: $relative" }
    "/reference:$path"
}
$dll = Join-Path $dist 'CasePreview.Excel.dll'
$exe = Join-Path $dist 'CaseLensSetup.exe'
$setup = Join-Path $work 'Setup.g.cs'
& $csc /nologo /target:library /platform:anycpu /optimize+ /codepage:65001 "/out:$dll" @argsPia /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /reference:System.Core.dll (Join-Path $PSScriptRoot 'src\CaseLens.cs')
if ($LASTEXITCODE) { throw 'Add-in compilation failed' }
$digest = (Get-FileHash -LiteralPath $dll -Algorithm SHA256).Hash
$source = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'src\Setup.cs'))
if (!$source.Contains('__DLL_SHA256__')) { throw 'Missing checksum placeholder' }
[IO.File]::WriteAllText($setup,$source.Replace('__DLL_SHA256__',$digest))
& $csc /nologo /codepage:65001 /platform:x64 /optimize+ /target:winexe "/out:$exe" /reference:System.Windows.Forms.dll $setup
if ($LASTEXITCODE) { throw 'Installer compilation failed' }
Copy-Item -LiteralPath (Join-Path $PSScriptRoot '..\LICENSE') -Destination $dist -Force
Get-FileHash -LiteralPath $dll,$exe | Select-Object Hash,Path
