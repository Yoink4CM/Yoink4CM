# Lists the computers in $SearchOU that no one has logged into for $DaysInactive days.
# Nothing is moved; filter_old_pcs.ps1 does that. Settings are in config.ps1.

. (Join-Path $PSScriptRoot 'config.ps1')
. (Join-Path $PSScriptRoot 'cleanad_common.ps1')

Initialize-CleanAD

Write-Host "Looking for computers in $SearchOU with no logon in the last $DaysInactive days..." -ForegroundColor Yellow
try {
	$Inactive = @(Get-InactiveComputers)
} catch {
	Stop-WithError "Could not search Active Directory. ($($_.Exception.Message))"
}

if ($Inactive.Count -eq 0) {
	Write-Host "No inactive computers found." -ForegroundColor Green
	Read-Host "`nPress Enter to close"
	exit 0
}

try {
	$ReportPath = New-ReportPath -Prefix 'Inactive_Computers'
	$Inactive | Export-Csv -Path $ReportPath -NoTypeInformation -ErrorAction Stop
} catch {
	Stop-WithError "Could not write the report. ($($_.Exception.Message))"
}

$Inactive | Format-Table Name, LastLogon, Created -AutoSize | Out-Host
Write-Host "Found $($Inactive.Count) inactive computer(s). Nothing was moved." -ForegroundColor Green
Write-Host "Report: $ReportPath"
Read-Host "`nPress Enter to close"
