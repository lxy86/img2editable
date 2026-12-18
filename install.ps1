# Install img2editable dependencies and install the skill locally
param(
    [string]$SkillDest = "$env:USERPROFILE\.gemini\config\skills\img2editable"
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "Installing Python dependencies..."
py -m pip install -r (Join-Path $root "requirements.txt")

Write-Host "Installing skill to $SkillDest ..."
New-Item -ItemType Directory -Force -Path $SkillDest | Out-Null
Copy-Item -Path (Join-Path $root "skills\img2editable\*") -Destination $SkillDest -Recurse -Force

Write-Host "Running unit tests..."
py -m pytest -q (Join-Path $root "tests")
Write-Host "Done! img2editable is ready."
