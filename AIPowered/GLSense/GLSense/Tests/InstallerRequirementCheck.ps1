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

Check 'InstallerRelease attribute' ([GLSense.Shared.InstallerRelease]::Read($IR.Assembly)) ([datetime]'2026-12-16')
Check 'Display' $IR::Display($d11) '11-Dec-2026'

# Task 2: Apply marks rows that need a later installer
function Row([string]$folder) { $r = New-Object GLSense.OnlineReleaseRow; $r.Version = '11.1.3'; $r.FolderName = $folder; $r }
$req = New-Object 'System.Collections.Generic.Dictionary[string,datetime]' ([StringComparer]::OrdinalIgnoreCase)
$req['v_new'] = $d11; $req['v_old'] = $d01
$rows = [GLSense.OnlineReleaseRow[]]@((Row 'v_new'), (Row 'v_old'), (Row 'v_none'))
$IR::Apply($rows, $req, $d01)
Check 'Apply later requirement flagged'  $rows[0].NeedsNewerInstaller $true
Check 'Apply flagged not selectable'     $rows[0].IsSelectable $false
Check 'Apply flagged status'             $rows[0].StatusText 'Needs installer of 11-Dec-2026'
Check 'Apply same date not flagged'      $rows[1].NeedsNewerInstaller $false
Check 'Apply no requirement not flagged' $rows[2].NeedsNewerInstaller $false
Check 'Apply no requirement selectable'  $rows[2].IsSelectable $true
$IR::Apply($rows, $req, [datetime]::MinValue)
Check 'Apply unknown host flags 01-Dec'  $rows[1].NeedsNewerInstaller $true
Check 'Apply unknown host, no req ok'    $rows[2].NeedsNewerInstaller $false

# Task 2: post-login decision (OnlineUpdateCheck.Decide is internal - called through reflection)
$decide = $IR.Assembly.GetType('GLSense.OnlineUpdateCheck').GetMethod('Decide', [Reflection.BindingFlags]'Static,NonPublic')
function Dated([string]$folder, [string]$date, $required) { $r = Row $folder; $r.ReleaseDate = $date; $r.RequiredInstaller = $required; $r }
$loaded = [datetime]'2026-12-02T10:00:00'
function Decide($rowList) { $decide.Invoke($null, @([GLSense.OnlineReleaseRow[]]$rowList, $loaded)) }
$res = Decide @((Dated 'v04' '2026-12-04T10:00:00' $null), (Dated 'v14' '2026-12-14T10:00:00' $d11))
Check 'Decide mixed -> installer'      $res.RequiredInstaller $d11
Check 'Decide mixed -> no reload'      $res.Reload $null
$res = Decide @((Dated 'v04' '2026-12-04T10:00:00' $null), (Dated 'v07' '2026-12-07T10:00:00' $null))
Check 'Decide compatible -> newest'    $res.Reload.FolderName 'v07'
Check 'Decide compatible -> no installer' $res.RequiredInstaller $null
$res = Decide @((Dated 'v01' '2026-12-01T10:00:00' $d11))
Check 'Decide older needing installer ignored' $res.RequiredInstaller $null

# Task 3: a pre-ticked row (classifier's default) that needs an installer is unticked
$t = Row 'v_new'; $t.IsChecked = $true
$IR::Apply([GLSense.OnlineReleaseRow[]]@($t), $req, $d01)
Check 'Apply unticks flagged row' $t.IsChecked $false
