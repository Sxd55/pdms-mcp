function Resolve-PdmsDir {
    param([string]$ExplicitDir = '')

    $candidates = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrEmpty($ExplicitDir)) {
        $candidates.Add($ExplicitDir)
    }
    foreach ($envName in @('PDMS_DIR', 'PDMS_EXE_DIR', 'AVEVA_DESIGN_DIR')) {
        $val = [Environment]::GetEnvironmentVariable($envName)
        if (-not [string]::IsNullOrEmpty($val)) { $candidates.Add($val) }
    }

    # 若 PDMS 正在运行，尝试读取其 des.exe 所在目录
    try {
        Get-Process -Name 'des' -ErrorAction SilentlyContinue | ForEach-Object {
            if ($_.Path) { $candidates.Add((Split-Path -Parent $_.Path)) }
        }
    } catch { }

    # 扫描常见盘符默认安装目录
    foreach ($drive in @('C:', 'D:', 'E:', 'F:')) {
        if (-not (Test-Path "$drive\")) { continue }
        foreach ($sub in @(
            'AVEVA\Plant\PDMS12.0.SP6',
            'PDMS\Plant\PDMS12.0.SP6',
            'Program Files (x86)\AVEVA\Plant\PDMS12.0.SP6',
            'Program Files\AVEVA\Plant\PDMS12.0.SP6'
        )) {
            $candidates.Add(([System.IO.Path]::Combine("$drive\", $sub)))
        }
    }

    foreach ($dir in $candidates) {
        if ([string]::IsNullOrEmpty($dir)) { continue }
        $dbDll = Join-Path $dir 'Aveva.Pdms.Database.dll'
        $xmlFile = Join-Path $dir 'DesignAddins.xml'
        if ((Test-Path $dbDll) -and (Test-Path $xmlFile)) {
            return (Resolve-Path $dir).Path
        }
    }

    throw "未能自动找到 PDMS 12.0.SP6 安装目录（需包含 Aveva.Pdms.Database.dll 与 DesignAddins.xml）。请通过 -PdmsDir 参数或 PDMS_DIR 环境变量手动指定。"
}
