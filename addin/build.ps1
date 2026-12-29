param(
    [string]$PdmsDir = ''
)

$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$rootDir   = Split-Path -Parent $scriptDir
$distDir   = Join-Path $rootDir 'dist'
$csc       = 'C:\Windows\Microsoft.NET\Framework\v3.5\csc.exe'

. (Join-Path $rootDir 'scripts\pdms_locate.ps1')
$resolvedPdmsDir = Resolve-PdmsDir -ExplicitDir $PdmsDir

if (-not (Test-Path $csc)) {
    throw "未找到 .NET Framework 3.5 编译器: $csc。请在 [启用或关闭 Windows 功能] 中勾选 .NET Framework 3.5。"
}

New-Item -ItemType Directory -Force -Path $distDir | Out-Null
$outDll = Join-Path $distDir 'PdmsMcpAddin.dll'

$sources = @(
    (Join-Path $scriptDir 'SimpleJson.cs'),
    (Join-Path $scriptDir 'LocalHttpBridge.cs'),
    (Join-Path $scriptDir 'PdmsService.cs'),
    (Join-Path $scriptDir 'PdmsMcpAddin.cs')
)

$refs = @(
    'System.dll',
    'System.Windows.Forms.dll',
    (Join-Path $resolvedPdmsDir 'Aveva.ApplicationFramework.dll'),
    (Join-Path $resolvedPdmsDir 'Aveva.Pdms.Database.dll'),
    (Join-Path $resolvedPdmsDir 'Aveva.Pdms.Geometry.dll'),
    (Join-Path $resolvedPdmsDir 'Aveva.Pdms.Shared.dll'),
    (Join-Path $resolvedPdmsDir 'Aveva.Pdms.Utilities.dll')
)

$argsList = @(
    '/nologo',
    '/target:library',
    '/platform:x86',
    '/optimize+',
    "/out:$outDll"
)
foreach ($r in $refs) { $argsList += "/reference:$r" }
foreach ($s in $sources) { $argsList += $s }

Write-Host "PDMS 目录: $resolvedPdmsDir"
Write-Host "正在使用 .NET 3.5 (x86) 编译 PdmsMcpAddin.dll ..."
& $csc @argsList
if ($LASTEXITCODE -ne 0) {
    throw "编译失败，退出码: $LASTEXITCODE"
}

$asm = [System.Reflection.Assembly]::ReflectionOnlyLoadFrom($outDll)
Write-Host "[OK] 编译成功: $outDll"
Write-Host "     Runtime = $($asm.ImageRuntimeVersion), Size = $((Get-Item $outDll).Length) bytes"
