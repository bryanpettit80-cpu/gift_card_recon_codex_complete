[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$OperationsRoot,
    [Parameter(Mandatory = $true)][string]$DropboxRoot,
    [Parameter(Mandatory = $true)][string]$StateRoot,
    [Parameter(Mandatory = $true)][string]$DryRunReceipt,
    [switch]$EnableDelivery
)

$ErrorActionPreference = "Stop"
$taskName = "Gift Card Monday Pilot"
$description = "Gift Card reconciliation pilot: Darden Gmail intake and verified MICROS reporting."
if ((Get-TimeZone).Id -ne "Eastern Standard Time") {
    throw "Set the Windows task's local scheduling zone to Eastern before registering the pilot."
}
foreach ($path in @($OperationsRoot, $DropboxRoot, $StateRoot)) {
    if (!(Test-Path -LiteralPath $path -PathType Container) -or $path.Contains('"')) {
        throw "Pilot paths must be existing folders with valid Windows names."
    }
}
$receipt = Get-Content -LiteralPath $DryRunReceipt -Raw | ConvertFrom-Json
$eligible = @("PASS", "REVIEW", "DUPLICATE")
if ($receipt.mode -ne "dry_run" -or $receipt.delivery -ne "disabled" -or
    $receipt.stores.'9354'.status -notin $eligible -or $receipt.stores.'9355'.status -notin $eligible -or
    (Resolve-Path -LiteralPath $OperationsRoot).Path -ne $receipt.operations_root -or
    (Resolve-Path -LiteralPath $DropboxRoot).Path -ne $receipt.dropbox_root) {
    throw "The dry run must verify Activity and MICROS for both stores in this operations workspace."
}
if ($EnableDelivery -and ($receipt.delivery_access -ne "verified" -or $receipt.delivery_destination -ne "aol")) {
    throw "Run the AOL delivery access check in dry-run mode before enabling email."
}

$runAt = (Get-Date).Date.AddHours(12)
while ($runAt.DayOfWeek -ne [DayOfWeek]::Monday -or $runAt -le (Get-Date)) { $runAt = $runAt.AddDays(1) }
$trigger = New-ScheduledTaskTrigger -Weekly -WeeksInterval 1 -DaysOfWeek Monday -At $runAt
$principal = New-ScheduledTaskPrincipal -UserId ([Security.Principal.WindowsIdentity]::GetCurrent().Name) `
    -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable -WakeToRun `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 40) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -RestartCount 3 -RestartInterval (New-TimeSpan -Hours 1)
$launcher = Join-Path $PSScriptRoot "run_monday_pilot.ps1"
$arguments = '-NoLogo -NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -OperationsRoot "{1}" -DropboxRoot "{2}" -StateRoot "{3}" -Scheduled' -f `
    $launcher, $OperationsRoot, $DropboxRoot, $StateRoot
if ($EnableDelivery) { $arguments += " -Deliver" }
$action = New-ScheduledTaskAction -Execute (Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\powershell.exe") `
    -Argument $arguments -WorkingDirectory $PSScriptRoot
$existing = Get-ScheduledTask -TaskName $taskName -TaskPath "\" -ErrorAction SilentlyContinue
if ($existing -and $existing.Description -ne $description) { throw "An unrelated scheduled task already has that name." }
Register-ScheduledTask -TaskName $taskName -TaskPath "\" -Description $description -Action $action `
    -Principal $principal -Trigger $trigger -Settings $settings -Force | Out-Null
$info = Get-ScheduledTaskInfo -TaskName $taskName -TaskPath "\"
if ($info.NextRunTime.Date -ne $runAt.Date -or $info.NextRunTime.TimeOfDay -ne $runAt.TimeOfDay) {
    Disable-ScheduledTask -TaskName $taskName -TaskPath "\" | Out-Null
    throw "Task Scheduler did not confirm the requested Monday noon trigger."
}
[pscustomobject]@{ Task = $taskName; NextRunEastern = $info.NextRunTime; EmailDelivery = [bool]$EnableDelivery }
