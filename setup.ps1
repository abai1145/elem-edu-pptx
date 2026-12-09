#Requires -Version 5.1
<#
.SYNOPSIS
  One-click setup for elem-edu-pptx on any Windows machine.
  1. Installs Node.js & Python dependencies.
  2. Generates 1080p designer textures & elementary education standard grids (Tianzige, Pinyin, etc.).
  3. Installs `elem-edu-pptx` & `video-deep-learner` skills into Antigravity (`~/.gemini/config/skills`),
     Claude Code (`~/.claude/skills`), and universal Agents (`~/.agents/skills`) with dynamic workspace binding.
#>
$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Definition
Set-Location $RepoRoot

Write-Host "=== [1/4] Installing Node.js vector & PPTX packages ===" -ForegroundColor Cyan
npm install --no-audit --no-fund

Write-Host "=== [2/4] Installing Python OOXML & audit dependencies ===" -ForegroundColor Cyan
python -m pip install -r requirements.txt --quiet

Write-Host "=== [3/4] Generating 1080p textures & elementary education vector vault ===" -ForegroundColor Cyan
node "$RepoRoot\02_engine_and_tools\build_asset_vault.js"

Write-Host "=== [4/4] Mounting skills into local AI Agent skill directories ===" -ForegroundColor Cyan
$TargetRoots = @(
  (Join-Path $HOME ".gemini\config\skills"),
  (Join-Path $HOME ".agents\skills")
)
if (Test-Path (Join-Path $HOME ".claude")) {
  $TargetRoots += (Join-Path $HOME ".claude\skills")
}

foreach ($Root in $TargetRoots) {
  foreach ($SkillName in @("elem-edu-pptx", "video-deep-learner")) {
    $Src = Join-Path $RepoRoot "skills\$SkillName"
    $Dst = Join-Path $Root $SkillName
    New-Item -ItemType Directory -Force -Path $Dst | Out-Null
    Copy-Item -Path "$Src\*" -Destination $Dst -Recurse -Force
    Set-Content -Path (Join-Path $Dst ".workspace_path") -Value $RepoRoot -Encoding UTF8 -NoNewline
    Write-Host "  -> Installed $SkillName to $Dst" -ForegroundColor Green
  }
}

Write-Host "`nAll set! elem-edu-pptx v3.0 is ready to build studio-grade presentations anywhere." -ForegroundColor Yellow
