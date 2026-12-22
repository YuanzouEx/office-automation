[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$python = Join-Path $repo '.venv\Scripts\python.exe'
if (-not (Test-Path -LiteralPath $python -PathType Leaf)) {
    throw "未找到虚拟环境解释器：$python。请先创建 .venv 并安装 requirements-build.txt。"
}

Push-Location $repo
try {
    & $python -m pip install --disable-pip-version-check -r requirements-build.txt
    if ($LASTEXITCODE -ne 0) { throw '安装打包依赖失败。' }

    $icon = Join-Path $repo 'assets\tool7.ico'
    $versionInfo = Join-Path $repo 'scripts\version_info.txt'
    & $python -m PyInstaller `
        --noconfirm `
        --clean `
        --onefile `
        --windowed `
        --log-level WARN `
        --name 'Tool7ExcelMerge' `
        --icon $icon `
        --add-data 'assets\tool7.ico;assets' `
        --hidden-import 'xlrd' `
        --hidden-import 'et_xmlfile' `
        --exclude-module 'pandas' `
        --exclude-module 'numpy' `
        --exclude-module 'PIL' `
        --exclude-module 'pytest' `
        --exclude-module 'pygments' `
        --exclude-module 'lxml' `
        --exclude-module 'setuptools' `
        --version-file $versionInfo `
        'merge_gui.py'
    if ($LASTEXITCODE -ne 0) { throw 'PyInstaller 打包失败。' }

    $artifact = Join-Path $repo 'dist\Tool7ExcelMerge.exe'
    if (-not (Test-Path -LiteralPath $artifact -PathType Leaf)) {
        throw "打包结束但未找到产物：$artifact"
    }
    $hash = (Get-FileHash -LiteralPath $artifact -Algorithm SHA256).Hash
    $size = (Get-Item -LiteralPath $artifact).Length
    Write-Output "BUILD_OK $artifact"
    Write-Output "SIZE_BYTES $size"
    Write-Output "SHA256 $hash"
}
finally {
    Pop-Location
}
