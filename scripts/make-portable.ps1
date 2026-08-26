# Create a clean portable copy of this project (no .venv, no caches).
#
# Usage:
#   powershell -ExecutionPolicy Bypass -File scripts\make-portable.ps1 [-Destination <path>]
#
# The copy excludes .venv/, __pycache__/, *.egg-info/, .ui-preview/, .pytest_cache/
# so it can travel between PCs without breaking uv-trampoline launchers.

param(
    [string]$Destination = ""
)

$Source = Split-Path -Parent $PSScriptRoot  # repo root

if (-not $Destination) {
    $Destination = Join-Path (Split-Path -Parent $Source) "outlook-classic-mcp-portable"
}

if (Test-Path $Destination) {
    Write-Host "[make-portable] Destination exists: $Destination"
    $answer = Read-Host "Overwrite? (y/N)"
    if ($answer -ne "y") { exit 1 }
    Remove-Item -Recurse -Force $Destination
}

$ExcludeDirs = @(".venv", "__pycache__", ".ui-preview", ".pytest_cache", ".git")
New-Item -ItemType Directory -Path $Destination | Out-Null

robocopy $Source $Destination /E /XD @($ExcludeDirs | ForEach-Object { Join-Path $Source $_ }) /XF "*.pyc" "*.egg-info" /NFL /NDL /NJH /NJS
# robocopy returns >= 8 on failure; 0-7 are success variants
if ($LASTEXITCODE -ge 8) {
    Write-Error "[make-portable] robocopy failed (exit $LASTEXITCODE)"
    exit 1
}

Write-Host "[make-portable] Clean portable copy created at:"
Write-Host "  $Destination"
Write-Host ""
Write-Host "On the target PC: cd into the copy, then run  python deploy.py"
