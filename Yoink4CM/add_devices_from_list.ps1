# Right-click a device collection > Yoink Software > Add devices from a list.
# Opens Notepad for a list of device names, then adds each one to the collection as a direct member.
param(
	[string]$CollectionId
)

$CMPSSuppressFastNotUsedCheck = $true

# Show the error and wait for Enter, so the window doesn't close before it can be read
function Stop-WithError {
	param([string]$Message)

	Write-Host "`nERROR: $Message" -ForegroundColor Red
	Read-Host "`nPress Enter to close"
	exit 2   # 2 = error already shown; the .bat only pauses for unexpected failures (1)
}

if (-not $CollectionId -or $CollectionId -like '##SUB*') {
	Stop-WithError "No collection was passed in. Right-click a device collection in the console and choose Yoink Software > Add devices from a list."
}

$ConfigPath = Join-Path $PSScriptRoot '..\config.ps1'
if (-not (Test-Path -LiteralPath $ConfigPath)) {
	Stop-WithError "config.ps1 was not found. Run 'integrate_with_ConfigMgr (run as administrator).bat' again."
}
. $ConfigPath

if (-not $Sitecode) {
	Stop-WithError "No site code found in config.ps1. Run 'integrate_with_ConfigMgr (run as administrator).bat' again."
}


# Locate the Config Mgr console (supports both the Configuration Manager and Endpoint Manager install folders)
$ConsoleBin = $null
if ($env:SMS_ADMIN_UI_PATH) {
	$ConsoleBin = Split-Path -Path $env:SMS_ADMIN_UI_PATH -Parent		# SMS_ADMIN_UI_PATH points at ...\AdminConsole\bin\i386
}
if (-not $ConsoleBin -or -not (Test-Path -LiteralPath (Join-Path $ConsoleBin 'ConfigurationManager.psd1'))) {
	$ConsoleBin = $null
	foreach ($Candidate in 'C:\Program Files (x86)\Microsoft Endpoint Manager\AdminConsole\bin', 'C:\Program Files (x86)\Microsoft Configuration Manager\AdminConsole\bin') {
		if (Test-Path -LiteralPath (Join-Path $Candidate 'ConfigurationManager.psd1')) {
			$ConsoleBin = $Candidate
			break
		}
	}
}
if (-not $ConsoleBin) {
	Stop-WithError "Microsoft Configuration Manager console not found on this machine."
}

try {
	Import-Module (Join-Path $ConsoleBin 'ConfigurationManager.psd1') -ErrorAction Stop

	# The module normally creates the site drive itself. If it didn't, connect using the
	# site server the console last connected to.
	$SiteDrive = $Sitecode.TrimEnd(':')
	if (-not (Get-PSDrive -Name $SiteDrive -PSProvider CMSite -ErrorAction SilentlyContinue)) {
		$SiteServer = (Get-ItemProperty -Path 'HKCU:\Software\Microsoft\ConfigMgr10\AdminUI\MRU\1' -ErrorAction SilentlyContinue).ServerName
		if (-not $SiteServer) {
			throw "Site '$SiteDrive' is not available and no recent site server was found for this user."
		}
		New-PSDrive -Name $SiteDrive -PSProvider CMSite -Root $SiteServer -ErrorAction Stop | Out-Null
	}

	Set-Location "$($SiteDrive):" -ErrorAction Stop
} catch {
	Stop-WithError "Failed to connect to site $($Sitecode). Check that the site code is correct and you have permissions in Configuration Manager.`nDetails: $($_.Exception.Message)"
}

$Collection = Get-CMDeviceCollection -Id $CollectionId -ErrorAction SilentlyContinue
if (-not $Collection) {
	Stop-WithError "Device collection '$CollectionId' was not found."
}
$CollectionName = $Collection.Name
Write-Host "Collection: $CollectionName ($CollectionId)" -ForegroundColor Yellow


# Get the list of device names from Notepad
$ListPath = Join-Path $env:TEMP "Yoink - add devices to $CollectionId.txt"
$Header = @(
	"# Paste the device names to add to '$CollectionName' below, one per line."
	"# Then save (Ctrl+S) and close Notepad. Lines starting with # are ignored."
	""
)
Set-Content -LiteralPath $ListPath -Value $Header

Start-Process notepad.exe -ArgumentList "`"$ListPath`""
# Notepad can open the file as a tab in a window that's already open, so don't rely on waiting for it to exit
Read-Host "`nPaste the device names into Notepad and save. Then press Enter here to add them"

$Names = @()
$Seen = @{}
foreach ($Line in (Get-Content -LiteralPath $ListPath)) {
	$Name = $Line.Trim()
	if (-not $Name -or $Name.StartsWith('#')) { continue }
	if ($Seen.ContainsKey($Name.ToLower())) { continue }
	$Seen[$Name.ToLower()] = $true
	$Names += $Name
}
Remove-Item -LiteralPath $ListPath -ErrorAction SilentlyContinue

if ($Names.Count -eq 0) {
	Write-Host "No device names were entered. Nothing was added." -ForegroundColor Yellow
	Read-Host "`nPress Enter to close"
	exit 0
}


Write-Host "`nAdding $($Names.Count) device(s) to '$CollectionName'..." -ForegroundColor Yellow
$Added = 0
$AlreadyMember = 0
$Problems = @()

foreach ($Name in $Names) {
	try {
		$Devices = @(Get-CMDevice -Name $Name -ErrorAction SilentlyContinue)

		# A name can have more than one record (for example an old, obsolete one). Prefer the current ones.
		$Current = @($Devices | Where-Object { -not $_.IsObsolete })
		if ($Current.Count -gt 0) { $Devices = $Current }

		if ($Devices.Count -eq 0) {
			$Problems += "$($Name): not found in Configuration Manager"
			Write-Host "  $($Name): not found" -ForegroundColor DarkYellow
			continue
		}
		if ($Devices.Count -gt 1) {
			$Problems += "$($Name): $($Devices.Count) devices have this name (ResourceIDs: $(($Devices | ForEach-Object { $_.ResourceID }) -join ', ')); add the right one by hand"
			Write-Host "  $($Name): $($Devices.Count) devices have this name, skipped" -ForegroundColor DarkYellow
			continue
		}

		$Device = $Devices[0]
		if (Get-CMDeviceCollectionDirectMembershipRule -CollectionId $CollectionId -ResourceId $Device.ResourceID -ErrorAction SilentlyContinue) {
			$AlreadyMember++
			Write-Host "  $($Name): already in the collection"
			continue
		}

		Add-CMDeviceCollectionDirectMembershipRule -CollectionId $CollectionId -ResourceId $Device.ResourceID -ErrorAction Stop
		$Added++
		Write-Host "  $($Name): added" -ForegroundColor Green
	} catch {
		$Problems += "$($Name): $($_.Exception.Message)"
		Write-Host "  $($Name): failed - $($_.Exception.Message)" -ForegroundColor Red
	}
}

if ($Added -gt 0) {
	# Refresh membership now so the new devices show up without waiting for the schedule
	Invoke-CMCollectionUpdate -CollectionId $CollectionId -ErrorAction SilentlyContinue
}

Write-Host "`n--- Summary for '$CollectionName' ---" -ForegroundColor Yellow
Write-Host "Added: $Added   Already in the collection: $AlreadyMember   Not added: $($Problems.Count)"
if ($Problems.Count -gt 0) {
	Write-Host "`nNot added:" -ForegroundColor Yellow
	$Problems | ForEach-Object { Write-Host "  - $_" }
}
if ($Added -gt 0) {
	Write-Host "`nMembership update started. If the devices don't appear, refresh the collection in the console (F5)." -ForegroundColor DarkGray
	Write-Host "Devices outside the collection's limiting collection ('$($Collection.LimitToCollectionName)') won't appear as members." -ForegroundColor DarkGray
}

Read-Host "`nPress Enter to close"
