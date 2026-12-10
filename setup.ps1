#Requires -Version 5.1
<#
.SYNOPSIS
  One-click setup for the `elem-edu-pptx` Antigravity Plugin & Creative Engine (v6.0).
  1. Installs Node.js & Python dependencies.
  2. Generates 1080p designer textures & elementary education standard grids.
  3. Packages & installs the full `elem-edu-pptx` plugin (`plugin.json`, `rules/AGENTS.md`,
     `hooks.json` smart prompt injector, `agents/`, `skills/`, `assets/logo.svg`) into
     `~/.gemini/config/plugins/elem-edu-pptx` (removing legacy loose skills to prevent collisions),
     and syncs standalone skills for universal `.agents` / `.claude` harnesses.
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

Write-Host "=== [4/4] Installing 'elem-edu-pptx' Antigravity Plugin (with Smart Prompt Injection) ===" -ForegroundColor Cyan
$PluginDst = Join-Path $HOME ".gemini\config\plugins\elem-edu-pptx"
if (Test-Path $PluginDst) {
  Remove-Item -Path $PluginDst -Recurse -Force
}
New-Item -ItemType Directory -Force -Path $PluginDst | Out-Null

foreach ($Item in @("plugin.json", "README.md", "hooks.json", "assets", "hooks", "rules", "agents", "skills")) {
  $SrcItem = Join-Path $RepoRoot $Item
  if (Test-Path $SrcItem) {
    Copy-Item -Path $SrcItem -Destination (Join-Path $PluginDst $Item) -Recurse -Force
  }
}

# Bundle distilled Human-DNA PPTX Capsules, Native Motion Wheels & Catalog directly inside the installed plugin!
$CapSrc = Join-Path $RepoRoot "06_human_template_bank\capsules"
if (Test-Path $CapSrc) {
  Copy-Item -Path $CapSrc -Destination (Join-Path $PluginDst "capsules") -Recurse -Force
}
$WheelSrc = Join-Path $RepoRoot "06_human_template_bank\motion_wheels"
if (Test-Path $WheelSrc) {
  Copy-Item -Path $WheelSrc -Destination (Join-Path $PluginDst "motion_wheels") -Recurse -Force
}
foreach ($BankDoc in @("CATALOG.md", "CAPSULE_INDEX.json", "HUMAN_DESIGN_DECONSTRUCTION.md")) {
  $DocSrc = Join-Path $RepoRoot "06_human_template_bank\$BankDoc"
  if (Test-Path $DocSrc) {
    Copy-Item -Path $DocSrc -Destination (Join-Path $PluginDst $BankDoc) -Force
  }
}

# Bind dynamic workspace pointers inside plugin & bundled skills (zero hardcoded username paths!)
Set-Content -Path (Join-Path $PluginDst ".workspace_path") -Value $RepoRoot -Encoding UTF8 -NoNewline
foreach ($SkillName in @("elem-edu-pptx", "video-deep-learner")) {
  $BundledSkillDir = Join-Path $PluginDst "skills\$SkillName"
  if (Test-Path $BundledSkillDir) {
    Set-Content -Path (Join-Path $BundledSkillDir ".workspace_path") -Value $RepoRoot -Encoding UTF8 -NoNewline
  }
  # Clean up legacy loose skill copies under ~/.gemini/config/skills to avoid duplicate registration
  $LegacyLoose = Join-Path $HOME ".gemini\config\skills\$SkillName"
  if (Test-Path $LegacyLoose) {
    Remove-Item -Path $LegacyLoose -Recurse -Force
    Write-Host "  -> Consolidated legacy loose skill: $LegacyLoose" -ForegroundColor DarkGray
  }
}
Write-Host "  -> Installed full Antigravity Plugin to $PluginDst" -ForegroundColor Green

# Also sync skills to universal ~/.agents/skills & ~/.claude/skills for cross-harness portability
$OtherRoots = @((Join-Path $HOME ".agents\skills"))
if (Test-Path (Join-Path $HOME ".claude")) {
  $OtherRoots += (Join-Path $HOME ".claude\skills")
}
foreach ($Root in $OtherRoots) {
  foreach ($SkillName in @("elem-edu-pptx", "video-deep-learner")) {
    $Src = Join-Path $RepoRoot "skills\$SkillName"
    $Dst = Join-Path $Root $SkillName
    New-Item -ItemType Directory -Force -Path $Dst | Out-Null
    Copy-Item -Path "$Src\*" -Destination $Dst -Recurse -Force
    Set-Content -Path (Join-Path $Dst ".workspace_path") -Value $RepoRoot -Encoding UTF8 -NoNewline
  }
}

Write-Host "`nAll set! Plugin 'elem-edu-pptx' v8.5 (Zero-Code JSON Deck Composer + 19 Capsules + 5 Native Motion Wheels + 7 Free Image APIs) is active." -ForegroundColor Yellow
