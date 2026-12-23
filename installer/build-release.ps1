param(
    [ValidatePattern('^\d+\.\d+\.\d+$')]
    [string]$Version = '1.0.0',
    [string]$Iscc = 'ISCC.exe'
)

$ErrorActionPreference = 'Stop'
$compiler = (Get-Command $Iscc -CommandType Application -ErrorAction Stop).Source
Push-Location (Split-Path -Parent $PSScriptRoot)
try {
    dotnet publish src/ExcelSeqEditor.App/ExcelSeqEditor.App.csproj -c Release -r win-x64 --self-contained true `
        -p:Version=$Version -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true `
        -p:EnableCompressionInSingleFile=true -p:PublishTrimmed=false -p:DebugType=None -o publish/portable
    if ($LASTEXITCODE -ne 0) { throw 'dotnet publish failed' }

    $exe = Get-Item 'publish/portable/ExcelSeqEditor.exe'
    & $compiler /Qp "/DAppVersion=$Version" 'installer/ExcelSeqEditor.iss'
    if ($LASTEXITCODE -ne 0) { throw 'Inno Setup failed' }
    $setup = Get-Item "publish/installer/ExcelSeqEditor-$Version-win-x64-Setup.exe"
    Get-FileHash -Algorithm SHA256 -LiteralPath @($exe.FullName, $setup.FullName) | Format-List
}
finally {
    Pop-Location
}
