# Used by "integrate_with_ConfigMgr (run as administrator).bat".
# Looks for the Configuration Manager site codes this machine already knows about, lets the user pick one
# or type a different one, and writes the chosen 3-character code (without a colon) to -OutFile.
# Exits 1 if nothing was chosen, so the batch file falls back to its own prompt.

param(
	[Parameter(Mandatory = $true)][string]$ConsolePath,		# ...\AdminConsole folder
	[Parameter(Mandatory = $true)][string]$OutFile			# file to write the chosen site code to
)

$CMPSSuppressFastNotUsedCheck = $true

# Site codes are 3 letters or digits
function Test-SiteCode {
	param([string]$Code)
	return ($Code -match '^[A-Za-z0-9]{3}$')
}

$Found = [ordered]@{}		# site code -> where it was found
function Add-Found {
	param([string]$Code, [string]$Where)

	if (-not $Code) { return }
	$Code = $Code.Trim().TrimEnd(':').ToUpper()
	if (-not (Test-SiteCode $Code)) { return }
	if ($Found.Contains($Code)) {
		if ($Found[$Code] -notlike "*$Where*") { $Found[$Code] += "; $Where" }
	} else {
		$Found[$Code] = $Where
	}
}

Write-Host "Looking for Configuration Manager site codes on this machine..."

# 1. Sites the console module connects to (the site the console last used)
$Module = Join-Path $ConsolePath 'bin\ConfigurationManager.psd1'
if (Test-Path -LiteralPath $Module) {
	try {
		Import-Module $Module -ErrorAction Stop
		foreach ($Drive in @(Get-PSDrive -PSProvider CMSite -ErrorAction SilentlyContinue)) {
			Add-Found $Drive.Name "console connection to $($Drive.Root)"
		}
	} catch {
		Write-Host "  Could not load the Configuration Manager PowerShell module: $($_.Exception.Message)" -ForegroundColor DarkYellow
	}
}

# 2. Site servers this user has connected the console to. Ask each one (SMS Provider) for its site code.
$Servers = @(Get-ChildItem -Path 'HKCU:\Software\Microsoft\ConfigMgr10\AdminUI\MRU' -ErrorAction SilentlyContinue |
	ForEach-Object { (Get-ItemProperty -Path $_.PSPath -ErrorAction SilentlyContinue).ServerName } |
	Where-Object { $_ } | Select-Object -Unique)
foreach ($Server in $Servers) {
	if (@($Found.Values) -like "*$Server*") { continue }
	Write-Host "  Checking $Server..."
	try {
		foreach ($Provider in @(Get-WmiObject -ComputerName $Server -Namespace 'root\SMS' -Class 'SMS_ProviderLocation' -ErrorAction Stop)) {
			Add-Found $Provider.SiteCode "console connection to $Server"
		}
	} catch {
		Write-Host "  Could not reach $($Server): $($_.Exception.Message)" -ForegroundColor DarkYellow
	}
}

# 3. This machine is a site server
Add-Found (Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\SMS\Identification' -ErrorAction SilentlyContinue).'Site Code' 'this machine is a site server'

# 4. This machine is a Configuration Manager client
Add-Found (Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\SMS\Mobile Client' -ErrorAction SilentlyContinue).AssignedSiteCode "this machine's Configuration Manager client"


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

function Read-ManualCode {
	while ($true) {
		$Code = Read-Answer "Enter the 3-character Site Code (e.g., ABC)"
		$Code = $Code.TrimEnd(':')
		if (Test-SiteCode $Code) { return $Code.ToUpper() }
		Write-Host "ERROR: Site Code must be exactly 3 letters or numbers." -ForegroundColor Red
	}
}

$Codes = @($Found.Keys)
$Choice = $null

if ($Codes.Count -gt 0) {
	while (-not $Choice) {
		Write-Host ""
		Write-Host "Which site should Yoink4CM use?"
		Write-Host ""
		for ($i = 0; $i -lt $Codes.Count; $i++) {
			Write-Host ("  {0,3}. {1}   ({2})" -f ($i + 1), $Codes[$i], $Found[$Codes[$i]])
		}
		Write-Host ""
		Write-Host "    M. Type a different site code"
		Write-Host ""

		$Answer = Read-Answer "Enter a number (or press Enter for 1)"
		$Number = 0
		if ($Answer -eq '') {
			$Choice = $Codes[0]
		} elseif ($Answer -eq 'm' -or $Answer -eq 'M') {
			$Choice = Read-ManualCode
		} elseif ([int]::TryParse($Answer, [ref]$Number) -and $Number -ge 1 -and $Number -le $Codes.Count) {
			$Choice = $Codes[$Number - 1]
		} else {
			Write-Host "ERROR: '$Answer' is not one of the choices above." -ForegroundColor Red
		}
	}
} else {
	Write-Host "No site codes were found on this machine. Please type it instead." -ForegroundColor Yellow
	$Choice = Read-ManualCode
}

Write-Host "Site Code selected: $Choice"

try {
	Set-Content -LiteralPath $OutFile -Value $Choice -Encoding ASCII -ErrorAction Stop
} catch {
	Write-Host "ERROR: Failed to save the site code: $($_.Exception.Message)" -ForegroundColor Red
	exit 1
}

exit 0
