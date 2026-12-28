[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$OperationsRoot,
    [Parameter(Mandatory = $true)][string]$DropboxRoot,
    [Parameter(Mandatory = $true)][string]$StateRoot,
    [string]$WeekEnding = "",
    [switch]$Scheduled,
    [switch]$Deliver,
    [switch]$VerifyDelivery
)

$ErrorActionPreference = "Stop"
$easternZone = [TimeZoneInfo]::FindSystemTimeZoneById("Eastern Standard Time")
$easternTime = [TimeZoneInfo]::ConvertTime([DateTimeOffset]::Now, $easternZone)

if ($Scheduled) {
    if ($WeekEnding -or $VerifyDelivery) { throw "A scheduled run always chooses the previous Sunday." }
    if ($easternTime.DayOfWeek -ne [DayOfWeek]::Monday -or $easternTime.Hour -lt 12 -or $easternTime.Hour -ge 17) {
        Write-Output "Gift Card Monday Pilot is outside the Monday noon-to-5 p.m. Eastern start window."
        exit 1
    }
    $WeekEnding = $easternTime.Date.AddDays(-1).ToString("yyyy-MM-dd")
}
elseif ($Deliver) {
    throw "Email delivery is only available through the verified Monday schedule."
}
elseif (!$WeekEnding) {
    $daysSinceSunday = [int]$easternTime.DayOfWeek
    if ($daysSinceSunday -eq 0) { $daysSinceSunday = 7 }
    $WeekEnding = $easternTime.Date.AddDays(-$daysSinceSunday).ToString("yyyy-MM-dd")
}

. (Join-Path $PSScriptRoot "runtime.ps1")
$runtime = Initialize-GiftCardReconRuntime -ProgramRoot $PSScriptRoot -SkipInstall
$pilotArguments = @("-B", "-m", "gift_card_recon.pilot", "--week-ending", $WeekEnding,
    "--operations-root", $OperationsRoot, "--dropbox-root", $DropboxRoot, "--state-root", $StateRoot)
if ($Scheduled) { $pilotArguments += "--execute" }
if ($Deliver) {
    $pilotArguments += "--deliver"
    if ($easternTime.Hour -lt 15) { $pilotArguments += "--defer-held-delivery" }
}
if ($VerifyDelivery) { $pilotArguments += "--verify-delivery" }

if ($Scheduled) {
    $log = Join-Path $StateRoot "last-scheduled-console.log"
    & $runtime.PythonPath @pilotArguments *> $log
}
else {
    & $runtime.PythonPath @pilotArguments
}
exit $LASTEXITCODE
