<#
Automatic Word 安装脚本（Windows）。

  .\install.ps1                装依赖，并列出本机有哪些 AI、接没接上
  .\install.ps1 auto           接到本机检测到的全部 AI
  .\install.ps1 codex claude   只接指定的（codex claude workbuddy doubao antigravity gemini cursor trae kimi opencode claude-desktop）
  .\install.ps1 codex -Remove  撤掉
#>
param(
    [Parameter(ValueFromRemainingArguments = $true)][string[]]$Targets = @(),
    [switch]$Remove
)
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$venvPy = Join-Path $root '.venv\Scripts\python.exe'
if (-not (Test-Path $venvPy)) {
    if (Get-Command uv -ErrorAction SilentlyContinue) {
        uv venv (Join-Path $root '.venv') --python 3.12
        uv pip install --python $venvPy -r (Join-Path $root 'requirements.txt')
    } else {
        python -m venv (Join-Path $root '.venv')
        & $venvPy -m pip install -r (Join-Path $root 'requirements.txt')
    }
}
& $venvPy -c "import win32com.client, yaml, mcp; print('OK')"
if ($LASTEXITCODE -ne 0) { throw '依赖没装好，请看上面的报错' }
$a = @((Join-Path $root 'scripts\connect.py')) + ($Targets | ForEach-Object { $_ -split ',' } | Where-Object { $_ })
if ($Remove) { $a += '--remove' }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
& $venvPy @a
exit $LASTEXITCODE
