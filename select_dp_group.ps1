# Used by "integrate_with_ConfigMgr (run as administrator).bat".
# Lists the Distribution Point Groups in Configuration Manager, lets the user pick one by number,
# and appends the choice to config.ps1 as $DistributionPointGroup.

param(
	[Parameter(Mandatory = $true)][string]$SiteCode,		# e.g. "ABC:" or "ABC"
	[Parameter(Mandatory = $true)][string]$ConsolePath,		# ...\AdminConsole folder
	[Parameter(Mandatory = $true)][string]$ConfigPath		# config.ps1 to append to
)

$SiteCode = $SiteCode.Trim().TrimEnd(':')
$CMPSSuppressFastNotUsedCheck = $true

# Returns the Distribution Point Group names, or $null if Configuration Manager can't be reached.
function Get-DPGroupNames {
	$Module = Join-Path $ConsolePath 'bin\ConfigurationManager.psd1'
	if (-not (Test-Path -LiteralPath $Module)) {
		Write-Host "Configuration Manager PowerShell module not found at $Module" -ForegroundColor Yellow
		return $null
	}

	try {
		Import-Module $Module -ErrorAction Stop

		# The module normally creates the site drive itself. If it didn't, connect using the
		# site server the console last connected to.
		if (-not (Get-PSDrive -Name $SiteCode -PSProvider CMSite -ErrorAction SilentlyContinue)) {
			$SiteServer = (Get-ItemProperty -Path 'HKCU:\Software\Microsoft\ConfigMgr10\AdminUI\MRU\1' -ErrorAction SilentlyContinue).ServerName
			if (-not $SiteServer) {
				Write-Host "Could not find a site server for site '$SiteCode'. Open the Configuration Manager console once as this user, then try again." -ForegroundColor Yellow
				return $null
			}
			New-PSDrive -Name $SiteCode -PSProvider CMSite -Root $SiteServer -Scope Script -ErrorAction Stop | Out-Null
		}

		Push-Location "$($SiteCode):"
		try {
			# Leading comma keeps a single group as a one-item list instead of a plain string
			return ,@(Get-CMDistributionPointGroup -ErrorAction Stop | Select-Object -ExpandProperty Name | Sort-Object)
		} finally {
			Pop-Location
		}
	} catch {
		Write-Host "Could not read Distribution Point Groups from site '$SiteCode': $($_.Exception.Message)" -ForegroundColor Yellow
		return $null
	}
}

# Read-Host returns $null when there is no more input (e.g. the window's input was closed).
# Stop instead of asking forever; the batch file then falls back to its own prompt.
function Read-Answer {
	param([string]$Prompt)

	$Answer = Read-Host $Prompt
	if ($null -eq $Answer) {
		Write-Host "No input received." -ForegroundColor Red
		exit 1
	}
	return $Answer.Trim()
}

function Read-ManualName {
	return Read-Answer "Enter the Distribution Point Group name (leave blank to skip automatic distribution)"
}

Write-Host "Looking up Distribution Point Groups for site '$SiteCode'..."
$Groups = Get-DPGroupNames

$Choice = $null
if ($Groups -and $Groups.Count -gt 0) {
	while ($null -eq $Choice) {
		Write-Host ""
		Write-Host "Which Distribution Point Group should new packages and applications be distributed to?"
		Write-Host ""
		for ($i = 0; $i -lt $Groups.Count; $i++) {
			Write-Host ("  {0,3}. {1}" -f ($i + 1), $Groups[$i])
		}
		Write-Host ""
		Write-Host "    0. Don't distribute content automatically"
		Write-Host "    M. Type a name manually"
		Write-Host ""

		$Answer = Read-Answer "Enter a number"
		$Number = 0
		if ($Answer -eq '0') {
			$Choice = ''
		} elseif ($Answer -eq 'm' -or $Answer -eq 'M') {
			$Choice = Read-ManualName
		} elseif ([int]::TryParse($Answer, [ref]$Number) -and $Number -ge 1 -and $Number -le $Groups.Count) {
			$Choice = $Groups[$Number - 1]
		} else {
			Write-Host "ERROR: '$Answer' is not one of the choices above." -ForegroundColor Red
		}
	}
} else {
	if ($null -ne $Groups) {
		Write-Host "No Distribution Point Groups were found in site '$SiteCode'." -ForegroundColor Yellow
	}
	Write-Host "You can type the group name instead, or leave it blank and distribute content yourself."
	$Choice = Read-ManualName
}

if ($Choice) {
	Write-Host "Distribution Point Group selected: $Choice"
} else {
	Write-Host "No Distribution Point Group selected. Content will not be distributed automatically."
}

# Single-quoted so names containing $ or " are written literally; ' is escaped by doubling.
$Line = '$DistributionPointGroup = ''' + ($Choice -replace "'", "''") + ''''
try {
	Add-Content -LiteralPath $ConfigPath -Value $Line -ErrorAction Stop
} catch {
	Write-Host "ERROR: Failed to write the Distribution Point Group to $($ConfigPath): $($_.Exception.Message)" -ForegroundColor Red
	exit 1
}

exit 0
