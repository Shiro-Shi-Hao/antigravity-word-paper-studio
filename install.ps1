# Word Paper Studio - Windows 一键安装脚本
# 支持本地克隆后运行（.\install.ps1），也支持远程直接运行：
#   irm https://raw.githubusercontent.com/Shiro-Shi-Hao/antigravity-word-paper-studio/main/install.ps1 | iex

$ErrorActionPreference = "Stop"

$RepoZip = "https://github.com/Shiro-Shi-Hao/antigravity-word-paper-studio/archive/refs/heads/main.zip"
$PluginDir = Join-Path $env:USERPROFILE ".gemini\config\plugins\word-paper-studio"

Write-Host "=== Installing Word Paper Studio for Antigravity ===" -ForegroundColor Cyan

$ScriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { "" }
$IsLocalRepo = ($ScriptRoot -ne "") -and (Test-Path (Join-Path $ScriptRoot "server\main.py"))

$SourceDir = $ScriptRoot
$TempDir = ""

try {
    if (-not $IsLocalRepo) {
        Write-Host "[1/4] Downloading latest release from GitHub..." -ForegroundColor Yellow
        $TempDir = Join-Path ([System.IO.Path]::GetTempPath()) ("wps_install_" + [System.Guid]::NewGuid().ToString("N").Substring(0, 8))
        New-Item -ItemType Directory -Force -Path $TempDir | Out-Null
        $ZipPath = Join-Path $TempDir "repo.zip"
        Invoke-WebRequest -Uri $RepoZip -OutFile $ZipPath -UseBasicParsing
        Expand-Archive -Path $ZipPath -DestinationPath $TempDir -Force
        $SourceDir = (Get-ChildItem -Path $TempDir -Directory | Select-Object -First 1).FullName
    } else {
        Write-Host "[1/4] Using local repository: $SourceDir" -ForegroundColor Yellow
    }

    Write-Host "[2/4] Copying plugin files to $PluginDir ..." -ForegroundColor Yellow
    New-Item -ItemType Directory -Force -Path `
        (Join-Path $PluginDir "assets"), `
        (Join-Path $PluginDir "rules"), `
        (Join-Path $PluginDir "server"), `
        (Join-Path $PluginDir "skills\word-paper-studio"), `
        (Join-Path $PluginDir "ui") | Out-Null

    Copy-Item -Force (Join-Path $SourceDir "plugin.json") $PluginDir
    Copy-Item -Force (Join-Path $SourceDir "README.md") $PluginDir
    Copy-Item -Force (Join-Path $SourceDir "requirements.txt") $PluginDir
    Copy-Item -Force (Join-Path $SourceDir "assets\logo.svg") (Join-Path $PluginDir "assets\")
    Copy-Item -Force (Join-Path $SourceDir "rules\AGENTS.md") (Join-Path $PluginDir "rules\")
    Copy-Item -Force (Join-Path $SourceDir "server\docx_engine.py") (Join-Path $PluginDir "server\")
    Copy-Item -Force (Join-Path $SourceDir "server\main.py") (Join-Path $PluginDir "server\")
    Copy-Item -Force (Join-Path $SourceDir "skills\word-paper-studio\SKILL.md") (Join-Path $PluginDir "skills\word-paper-studio\")
    Copy-Item -Force (Join-Path $SourceDir "ui\app.html") (Join-Path $PluginDir "ui\")
    Copy-Item -Force (Join-Path $SourceDir "ui\card.html") (Join-Path $PluginDir "ui\")
    Copy-Item -Force (Join-Path $SourceDir "ui\app-with-deps.js") (Join-Path $PluginDir "ui\")

    Write-Host "[3/4] Setting up Python virtual environment & dependencies..." -ForegroundColor Yellow
    $VenvDir = Join-Path $PluginDir ".venv"
    $VenvPy = Join-Path $VenvDir "Scripts\python.exe"
    $ReqFile = Join-Path $PluginDir "requirements.txt"

    $UvCmd = Get-Command uv -ErrorAction SilentlyContinue
    if ($UvCmd) {
        & uv venv $VenvDir --clear | Out-Null
        & uv pip install --python $VenvPy -r $ReqFile
    } else {
        $PyCmd = $null
        foreach ($cand in @("python", "python3", "py")) {
            $c = Get-Command $cand -ErrorAction SilentlyContinue
            if ($c -and ($c.Source -notlike "*WindowsApps*")) {
                $PyCmd = $cand
                break
            }
        }
        if (-not $PyCmd) {
            throw "Python 3.10+ or uv is required. Install uv first: https://docs.astral.sh/uv/"
        }
        & $PyCmd -m venv $VenvDir
        & $VenvPy -m pip install --upgrade pip --quiet
        & $VenvPy -m pip install -r $ReqFile
    }

    Write-Host "[4/4] Generating mcp_config.json..." -ForegroundColor Yellow
    $PyPosix = $VenvPy.Replace("\", "/")
    $McpConfig = @{
        mcpServers = @{
            word_studio = @{
                command = $PyPosix
                args = @(
                    '${PLUGIN_ROOT}/server/main.py',
                    '--data-dir',
                    '${PLUGIN_DATA}'
                )
                env = @{
                    PYTHONUTF8 = "1"
                    PYTHONIOENCODING = "utf-8"
                }
            }
        }
    } | ConvertTo-Json -Depth 5
    [System.IO.File]::WriteAllText((Join-Path $PluginDir "mcp_config.json"), $McpConfig, [System.Text.UTF8Encoding]::new($false))

    Write-Host ""
    Write-Host "Installation complete!" -ForegroundColor Green
    Write-Host "Plugin path: $PluginDir"
    Write-Host "Open Antigravity -> click '+' in the right side pane -> select 'Word 论文' (restart or refresh MCP Servers if Antigravity was already open)." -ForegroundColor Cyan
} finally {
    if ($TempDir -and (Test-Path $TempDir)) {
        Remove-Item -Recurse -Force $TempDir -ErrorAction SilentlyContinue
    }
}
