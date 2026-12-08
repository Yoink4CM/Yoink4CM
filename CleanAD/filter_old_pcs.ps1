# Moves the computers in $SearchOU that no one has logged into for $DaysInactive days to $FilteredOU,
# and records what happened to each one. Settings are in config.ps1.

. (Join-Path $PSScriptRoot 'config.ps1')
. (Join-Path $PSScriptRoot 'cleanad_common.ps1')

Initialize-CleanAD -NeedFilteredOU

Write-Host "Looking for computers in $SearchOU with no logon in the last $DaysInactive days..." -ForegroundColor Yellow
try {
	$Inactive = @(Get-InactiveComputers)
} catch {
	Stop-WithError "Could not search Active Directory. ($($_.Exception.Message))"
}

if ($Inactive.Count -eq 0) {
	Write-Host "No inactive computers found. Nothing was moved." -ForegroundColor Green
	Read-Host "`nPress Enter to close"
	exit 0
}

foreach ($Computer in $Inactive) {
	$Computer | Add-Member -NotePropertyName 'Result' -NotePropertyValue 'Not moved yet'
}

# Write the list before moving anything, so there is a record even if the script stops part way
try {
	$ReportPath = New-ReportPath -Prefix 'Moved_Computers'
	$Inactive | Export-Csv -Path $ReportPath -NoTypeInformation -ErrorAction Stop
} catch {
	Stop-WithError "Could not write the report, so nothing was moved. ($($_.Exception.Message))"
}

Write-Host "Moving $($Inactive.Count) computer(s) to $FilteredOU..." -ForegroundColor Yellow
$Moved = 0
$Failed = 0
foreach ($Computer in $Inactive) {
	try {
		Move-ADObject -Identity $Computer.DistinguishedName -TargetPath $FilteredOU -ErrorAction Stop
		$Computer.Result = 'Moved'
		$Moved++
	} catch {
		$Computer.Result = "Failed: $($_.Exception.Message)"
		$Failed++
		Write-Host "  Could not move $($Computer.Name): $($_.Exception.Message)" -ForegroundColor Red
	}
}

try {
	$Inactive | Export-Csv -Path $ReportPath -NoTypeInformation -ErrorAction Stop
} catch {
	Write-Host "Could not update the report with the results. ($($_.Exception.Message))" -ForegroundColor Red
	$Inactive | Format-Table Name, Result -AutoSize | Out-Host
}

Write-Host "`nMoved: $Moved   Failed: $Failed" -ForegroundColor $(if ($Failed) { 'Yellow' } else { 'Green' })
Write-Host "Report: $ReportPath"
Read-Host "`nPress Enter to close"
