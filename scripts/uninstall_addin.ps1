param(
    [string]$PdmsDir = ''
)

$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $scriptDir 'pdms_locate.ps1')
$resolvedPdmsDir = Resolve-PdmsDir -ExplicitDir $PdmsDir

$dstDll  = Join-Path $resolvedPdmsDir 'PdmsMcpAddin.dll'
$xmlPath = Join-Path $resolvedPdmsDir 'DesignAddins.xml'

if (Test-Path $xmlPath) {
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    Copy-Item -Path $xmlPath -Destination "$xmlPath.uninstall_bak_$stamp" -Force
    [xml]$xml = Get-Content -Path $xmlPath -Encoding UTF8
    $nodes = @($xml.ArrayOfString.SelectNodes("string[text()='PdmsMcpAddin']"))
    foreach ($n in $nodes) {
        [void]$xml.ArrayOfString.RemoveChild($n)
    }
    $xml.Save($xmlPath)
    Write-Host "[1/2] 已从 $xmlPath 移除 PdmsMcpAddin（移除 $($nodes.Count) 项）。"
}

if (Test-Path $dstDll) {
    Remove-Item -Path $dstDll -Force
    Write-Host "[2/2] 已删除 $dstDll。"
} else {
    Write-Host "[2/2] 未检测到 $dstDll，跳过。"
}

Write-Host "卸载完成。若 PDMS 当前处于打开状态，重启后生效。"
