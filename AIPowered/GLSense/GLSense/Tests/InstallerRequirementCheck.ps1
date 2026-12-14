# Self-check for the installer-aware update rules (docs/superpowers/specs/2026-12-14-installer-aware-updates-design.md).
# Run after a Debug build:  powershell -NoProfile -File GLSense\Tests\InstallerRequirementCheck.ps1
# Exits 1 on the first failure.
param([string]$Bin = (Join-Path $PSScriptRoot '..\bin\Debug'))
$ErrorActionPreference = 'Stop'
Add-Type -Path (Join-Path $Bin 'GLSense.Contracts.dll')
Add-Type -Path (Join-Path $Bin 'GLSense.Shared.dll')
Add-Type -Path (Join-Path $Bin 'GLSense.dll')

function Check([string]$name, $actual, $expected) {
    if ("$actual" -ne "$expected") { Write-Host "FAIL $name : got '$actual', expected '$expected'"; exit 1 }
    Write-Host "ok   $name"
}
$d01 = [datetime]'2026-12-01'; $d11 = [datetime]'2026-12-11'
$IR = [GLSense.InstallerRequirement]

# Task 1: parsing
Check 'TryParse valid'   $IR::TryParse('2026-12-11') $d11
Check 'TryParse empty'   $IR::TryParse('') $null
Check 'TryParse other'   $IR::TryParse('11/12/2026') $null
Check 'TryParse null'    $IR::TryParse($null) $null

$idx = $IR::ReadIndex('[{"folderName":"v11.1.3_A","requiresInstaller":"2026-12-01"},{"folderName":"v11.1.3_B"},{"requiresInstaller":"2026-12-11"}]')
Check 'ReadIndex count'          $idx.Count 1
Check 'ReadIndex case-insensitive' $idx['V11.1.3_a'] $d01
Check 'ReadIndex bad json'       ($IR::ReadIndex('not json')).Count 0

Check 'ReadManifest array latest' $IR::ReadManifest('[{"requiresInstaller":"2026-12-01"},{"requiresInstaller":"2026-12-11"}]') $d11
Check 'ReadManifest object'       $IR::ReadManifest('{"requiresInstaller":"2026-12-11"}') $d11
Check 'ReadManifest none'         $IR::ReadManifest('[{"version":"11.1.3"}]') $null

Check 'InstallerRelease attribute' ([GLSense.Shared.InstallerRelease]::Read($IR.Assembly)) $d11
Check 'Display' $IR::Display($d11) '11-Dec-2026'
