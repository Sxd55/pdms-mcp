param(
    [string]$PdmsDir = '',
    [switch]$Rebuild
)

$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$rootDir   = Split-Path -Parent $scriptDir
$srcDll    = Join-Path $rootDir 'dist\PdmsMcpAddin.dll'

. (Join-Path $scriptDir 'pdms_locate.ps1')
$resolvedPdmsDir = Resolve-PdmsDir -ExplicitDir $PdmsDir

if ($Rebuild -or (-not (Test-Path $srcDll))) {
    Write-Host "[0/3] 未检测到编译产物或指定了 -Rebuild，正在自动编译..."
    & (Join-Path $rootDir 'addin\build.ps1') -PdmsDir $resolvedPdmsDir
}

$dstDll  = Join-Path $resolvedPdmsDir 'PdmsMcpAddin.dll'
$xmlPath = Join-Path $resolvedPdmsDir 'DesignAddins.xml'

# 1. 自动备份 DesignAddins.xml
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$backupPath = "$xmlPath.pdms_mcp_bak_$stamp"
Copy-Item -Path $xmlPath -Destination $backupPath -Force
Write-Host "[1/3] 已备份 DesignAddins.xml -> $backupPath"

# 2. 复制插件 DLL 到 PDMS 安装目录
try {
    Copy-Item -Path $srcDll -Destination $dstDll -Force
} catch {
    throw "复制 DLL 失败（可能因为 PDMS Design 正在运行并锁定了旧文件），请先关闭 PDMS 后重试：$($_.Exception.Message)"
}
Write-Host "[2/3] 已复制插件 DLL -> $dstDll"

# 3. 幂等注册 <string>PdmsMcpAddin</string>
[xml]$xml = Get-Content -Path $xmlPath -Encoding UTF8
$existing = $xml.ArrayOfString.string | Where-Object { $_ -eq 'PdmsMcpAddin' }
if ($existing) {
    Write-Host "[3/3] DesignAddins.xml 中已存在 PdmsMcpAddin，无需重复添加。"
} else {
    $node = $xml.CreateElement('string')
    $node.InnerText = 'PdmsMcpAddin'
    [void]$xml.ArrayOfString.AppendChild($node)
    $xml.Save($xmlPath)
    Write-Host "[3/3] 已将 PdmsMcpAddin 写入 DesignAddins.xml。"
}

Write-Host ""
Write-Host "安装完成！请重启 AVEVA PDMS 12.0.SP6 Design 模块，然后运行实连检测："
Write-Host "  python `"$rootDir\server\test_mcp_server.py`" --live"
