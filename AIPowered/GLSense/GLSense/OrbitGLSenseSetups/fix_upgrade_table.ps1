# OISR-23238: let a new MSI of the same version upgrade the installed one in a single msiexec /i.
# Visual Studio setup projects write two Upgrade rows:
#   PREVIOUSVERSIONSINSTALLED  VersionMax = ProductVersion, exclusive -> an installed 11.1.3 is not removed
#   NEWERPRODUCTFOUND          VersionMin = ProductVersion, inclusive -> an installed 11.1.3 stops the install
# This makes the first row inclusive (attribute 512) and deletes the second. Runs after adxpatch, before signing.
# Idempotent. Exit code 1 on any error so the build fails.
param([Parameter(Mandatory)][string]$MsiPath)
$ErrorActionPreference = 'Stop'

function Invoke-Com($obj, $name, $kind, $args2) { $obj.GetType().InvokeMember($name, $kind, $null, $obj, $args2) }
function Get-Rows($db) {
    $v = Invoke-Com $db 'OpenView' 'InvokeMethod' @('SELECT VersionMin,VersionMax,Attributes,ActionProperty FROM Upgrade')
    [void](Invoke-Com $v 'Execute' 'InvokeMethod' $null)
    while ($r = Invoke-Com $v 'Fetch' 'InvokeMethod' $null) {
        '  ' + (((1..4) | ForEach-Object { Invoke-Com $r 'StringData' 'GetProperty' @([int]$_) }) -join ' | ')
    }
    [void](Invoke-Com $v 'Close' 'InvokeMethod' $null)
}
function Exec($db, $sql) {
    $v = Invoke-Com $db 'OpenView' 'InvokeMethod' @($sql)
    [void](Invoke-Com $v 'Execute' 'InvokeMethod' $null)
    [void](Invoke-Com $v 'Close' 'InvokeMethod' $null)
}

try {
    if (-not (Test-Path -LiteralPath $MsiPath)) { throw "MSI not found: $MsiPath" }
    $installer = New-Object -ComObject WindowsInstaller.Installer
    $db = Invoke-Com $installer 'OpenDatabase' 'InvokeMethod' @((Resolve-Path -LiteralPath $MsiPath).Path, 1)  # transact
    Write-Host "[fix_upgrade_table] $MsiPath - Upgrade table before:"; Get-Rows $db | Write-Host

    # Attributes |= 512 (msidbUpgradeAttributesVersionMaxInclusive), done in script because SQL has no bitwise OR.
    $v = Invoke-Com $db 'OpenView' 'InvokeMethod' @("SELECT Attributes FROM Upgrade WHERE ActionProperty='PREVIOUSVERSIONSINSTALLED'")
    [void](Invoke-Com $v 'Execute' 'InvokeMethod' $null)
    $found = $false
    while ($r = Invoke-Com $v 'Fetch' 'InvokeMethod' $null) {
        $found = $true
        $a = [int](Invoke-Com $r 'IntegerData' 'GetProperty' @([int]1))
        if (($a -band 512) -eq 0) {
            Invoke-Com $r 'IntegerData' 'SetProperty' @([int]1, [int]($a -bor 512))
            [void](Invoke-Com $v 'Modify' 'InvokeMethod' @([int]4, $r))   # msiViewModifyReplace
        }
    }
    [void](Invoke-Com $v 'Close' 'InvokeMethod' $null)
    if (-not $found) { throw 'No PREVIOUSVERSIONSINSTALLED row in the Upgrade table.' }

    Exec $db "DELETE FROM Upgrade WHERE ActionProperty='NEWERPRODUCTFOUND'"
    [void](Invoke-Com $db 'Commit' 'InvokeMethod' $null)

    Write-Host '[fix_upgrade_table] Upgrade table after:'; Get-Rows $db | Write-Host
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($db) | Out-Null
    exit 0
}
catch {
    Write-Host "[fix_upgrade_table] ERROR: $($_.Exception.Message)"
    exit 1
}
