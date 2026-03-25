Param(
    [string]$Remote = "origin",
    [string]$Branch = "main"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Set-Location $PSScriptRoot

Write-Host "[1/3] Repository check..."
git rev-parse --is-inside-work-tree | Out-Null

Write-Host "[2/3] Current branch: $(git branch --show-current)"
Write-Host "[3/3] Pulling from $Remote/$Branch with --rebase --autostash..."
git pull --rebase --autostash $Remote $Branch

Write-Host "Done."
