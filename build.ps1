param([string]$Python = 'python')

$ErrorActionPreference = 'Stop'
Push-Location -LiteralPath $PSScriptRoot
try {
    $icon = (Resolve-Path -LiteralPath './app/report.ico').Path
    $web = (Resolve-Path -LiteralPath './app/web').Path
    & $Python -m PyInstaller --noconfirm --onefile --windowed --name SRMReportExporter `
        --icon $icon --add-data ('{0}:.' -f $icon) --add-data ('{0}:web' -f $web) --collect-data playwright `
        --exclude-module numpy --exclude-module pandas `
        --workpath './build/package' --specpath './build' --distpath './dist' './app/main.py'
    if ($LASTEXITCODE -ne 0) {
        throw "SRMReportExporter 打包失败（退出码 $LASTEXITCODE）。"
    }

    & $Python -m PyInstaller --noconfirm --onefile --console --name SRMReportMCP `
        --icon $icon --collect-data playwright `
        --exclude-module numpy --exclude-module pandas --exclude-module webview `
        --exclude-module clr --exclude-module pythonnet --exclude-module tkinter `
        --workpath './build/package' --specpath './build' --distpath './dist' './app/mcp_main.py'
    if ($LASTEXITCODE -ne 0) {
        throw "SRMReportMCP 打包失败（退出码 $LASTEXITCODE）。"
    }
} finally {
    Pop-Location
}
