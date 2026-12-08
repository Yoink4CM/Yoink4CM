# Shared by document_old_pcs.ps1 and filter_old_pcs.ps1. Expects config.ps1 to be loaded first.

# Show the error and wait for Enter, so the window doesn't close before it can be read
function Stop-WithError {
	param([string]$Message)

	Write-Host "`nERROR: $Message" -ForegroundColor Red
	Read-Host "`nPress Enter to close"
	exit 1
}

# Checks the AD module and the settings in config.ps1 before anything is searched or moved
function Initialize-CleanAD {
	param([switch]$NeedFilteredOU)

	try {
		Import-Module ActiveDirectory -ErrorAction Stop
	} catch {
		Stop-WithError "The ActiveDirectory PowerShell module isn't available. Install the RSAT Active Directory tools and try again."
	}

	if (-not ($DaysInactive -as [int]) -or [int]$DaysInactive -le 0) {
		Stop-WithError "Set `$DaysInactive in config.ps1 to a number of days greater than 0."
	}

	$OUs = @(@{ Name = 'SearchOU'; Value = $SearchOU })
	if ($NeedFilteredOU) { $OUs += @{ Name = 'FilteredOU'; Value = $FilteredOU } }
	foreach ($OU in $OUs) {
		if (-not $OU.Value) {
			Stop-WithError "Set `$$($OU.Name) in config.ps1."
		}
		try {
			Get-ADObject -Identity $OU.Value -ErrorAction Stop | Out-Null
		} catch {
			Stop-WithError "$($OU.Name) '$($OU.Value)' from config.ps1 was not found in Active Directory. ($($_.Exception.Message))"
		}
	}
}

# Computers in $SearchOU with no logon for $DaysInactive days. Computers that have never logged on
# are included once they are older than $DaysInactive. Computers already in $FilteredOU are left out.
function Get-InactiveComputers {
	$Cutoff = (Get-Date).AddDays(-[int]$DaysInactive)

	$Computers = Get-ADComputer -Filter * -SearchBase $SearchOU -SearchScope Subtree -Properties LastLogonTimeStamp, whenCreated -ErrorAction Stop
	foreach ($Computer in $Computers) {
		if ($FilteredOU -and $Computer.DistinguishedName -like "*,$FilteredOU") { continue }

		if ($Computer.LastLogonTimeStamp) {
			$LastLogon = [DateTime]::FromFileTime($Computer.LastLogonTimeStamp)
			if ($LastLogon -ge $Cutoff) { continue }
			$LastLogonText = $LastLogon.ToString('yyyy-MM-dd')
		} else {
			if ($Computer.whenCreated -ge $Cutoff) { continue }
			$LastLogonText = 'Never'
		}

		[PSCustomObject]@{
			Name              = $Computer.Name
			LastLogon         = $LastLogonText
			Created           = $Computer.whenCreated.ToString('yyyy-MM-dd')
			DistinguishedName = $Computer.DistinguishedName
		}
	}
}

# A new, dated report file in the "Documented Systems" folder (created if missing), so earlier reports are kept
function New-ReportPath {
	param([string]$Prefix)

	$Folder = Join-Path $PSScriptRoot 'Documented Systems'
	if (-not (Test-Path -LiteralPath $Folder)) {
		New-Item -Path $Folder -ItemType Directory -ErrorAction Stop | Out-Null
	}
	return (Join-Path $Folder ("{0}_{1}.csv" -f $Prefix, (Get-Date -Format 'yyyy-MM-dd_HHmmss')))
}
