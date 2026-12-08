param(
    [Parameter(Mandatory=$true)]
    [string]$TextFilePath,

    [Parameter(Mandatory=$true)]
    [string]$CollectionName,

    [Parameter(Mandatory=$true)]
    [string]$SiteCode
)

# Accept "ABC" or "ABC:"
$SiteCode = $SiteCode.Trim().TrimEnd(':')
$RestoreLocation = Get-Location

function Stop-WithError {
    param([string]$Message)

    Write-Error $Message
    Set-Location $RestoreLocation
    exit 1
}



#Read Hostnames (before connecting, so a relative path is resolved from where the script was started)

if (-not (Test-Path -LiteralPath $TextFilePath)) {
    Stop-WithError "The specified text file '$TextFilePath' does not exist."
}
$TextFilePath = (Resolve-Path -LiteralPath $TextFilePath).Path

$hostnames = @(Get-Content -LiteralPath $TextFilePath | ForEach-Object { $_.Trim() } | Where-Object { $_ })

if ($hostnames.Count -eq 0) {
    Write-Warning "The text file '$TextFilePath' is empty. No devices to add."
    exit 0
}



#Connect to Configuration Manager

Write-Host "Attempting to connect to Configuration Manager site: $SiteCode..."

# Locate the Config Mgr console (supports both the Configuration Manager and Endpoint Manager install folders)
$ConsoleBin = $null
if ($env:SMS_ADMIN_UI_PATH) {
    $ConsoleBin = Split-Path -Path $env:SMS_ADMIN_UI_PATH -Parent       # SMS_ADMIN_UI_PATH points at ...\AdminConsole\bin\i386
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
    Stop-WithError "Microsoft Configuration Manager console not found. Install the console on this machine and try again."
}

try {
    Import-Module (Join-Path $ConsoleBin 'ConfigurationManager.psd1') -ErrorAction Stop

    # Set the current location to the ConfigMgr site drive
    Set-Location "$($SiteCode):" -ErrorAction Stop

    Write-Host "Successfully connected to Configuration Manager site: $SiteCode."
}
catch {
    Stop-WithError "Failed to connect to Configuration Manager. Please ensure the console is installed, the site code is correct and you have sufficient permissions. Error: $($_.Exception.Message)"
}



#Validate Collection

Write-Host "Validating collection: $CollectionName..."

# Get-CMDeviceCollection returns nothing (rather than an error) when the collection doesn't exist
$collection = Get-CMDeviceCollection -Name $CollectionName -ErrorAction SilentlyContinue

if ($collection) {
    Write-Host "Collection '$CollectionName' found. Collection ID: $($collection.CollectionID)"
} else {
    # If the collection is not found, create it
    $LimitingCollectionName = "All Systems"
    Write-Warning "Collection '$CollectionName' not found. Creating a new device collection limited to '$LimitingCollectionName'..."

    try {
        $collection = New-CMDeviceCollection -Name $CollectionName -LimitingCollectionName $LimitingCollectionName -ErrorAction Stop
        Write-Host "Successfully created new device collection '$CollectionName'. Collection ID: $($collection.CollectionID)"
    }
    catch {
        Stop-WithError "Failed to create device collection '$CollectionName' using '$LimitingCollectionName'. Error: $($_.Exception.Message)"
    }
}
$CollectionId = $collection.CollectionID



#Add to Collection

Write-Host "Found $($hostnames.Count) hostnames in the file. Starting import..."

$addedCount = 0
$skippedCount = 0
$errorLog = @()

foreach ($hostname in $hostnames) {

    Write-Host "Processing hostname: $hostname" -ForegroundColor DarkCyan

    try {
        $devices = @(Get-CMDevice -Name $hostname -ErrorAction SilentlyContinue)

        # A name can have more than one record (for example an old, obsolete one). Prefer the current ones.
        $current = @($devices | Where-Object { -not $_.IsObsolete })
        if ($current.Count -gt 0) { $devices = $current }

        if ($devices.Count -eq 0) {
            Write-Warning "Device '$hostname' not found in Configuration Manager. Skipping."
            $skippedCount++
            $errorLog += "Skipped: Device '$hostname' not found in ConfigMgr."
        } elseif ($devices.Count -gt 1) {
            Write-Warning "There are $($devices.Count) devices named '$hostname' in Configuration Manager. Skipping; add the right one by hand."
            $skippedCount++
            $errorLog += "Skipped: $($devices.Count) devices named '$hostname' (ResourceIDs: $(($devices | ForEach-Object { $_.ResourceID }) -join ', '))."
        } else {
            $device = $devices[0]
            # Check if the device is already a member to avoid errors and redundant operations
            if (-not (Get-CMDeviceCollectionDirectMembershipRule -CollectionId $CollectionId -ResourceId $device.ResourceID -ErrorAction SilentlyContinue)) {
                Add-CMDeviceCollectionDirectMembershipRule -CollectionId $CollectionId -ResourceId $device.ResourceID -ErrorAction Stop
                Write-Host "Successfully added '$hostname' to collection '$CollectionName'." -ForegroundColor Green
                $addedCount++
            } else {
                Write-Host "Device '$hostname' is already a member of collection '$CollectionName'. Skipping." -ForegroundColor Yellow
                $skippedCount++
            }
        }
    }
    catch {
        Write-Error "Failed to add '$hostname' to collection '$CollectionName'. Error: $($_.Exception.Message)" -ErrorAction Continue
        $skippedCount++
        $errorLog += "Failed: '$hostname' - $($_.Exception.Message)"
    }
}

Set-Location $RestoreLocation



#Summary

Write-Host "`n--- Import Summary ---"
Write-Host "Total hostnames processed: $($hostnames.Count)"
Write-Host "Devices successfully added: $addedCount" -ForegroundColor Green
Write-Host "Devices skipped/failed: $skippedCount" -ForegroundColor Yellow

if ($errorLog.Count -gt 0) {
    Write-Host "`nDetails of skipped/failed devices:" -ForegroundColor Red
    $errorLog | ForEach-Object { Write-Host $_ }

    # Save the details next to the hostname list
    $LogPath = Join-Path (Split-Path -Parent $TextFilePath) ("audit2cm_skipped_{0}.txt" -f (Get-Date -Format 'yyyy-MM-dd_HHmmss'))
    try {
        $errorLog | Set-Content -LiteralPath $LogPath -ErrorAction Stop
        Write-Host "`nSaved to: $LogPath"
    } catch {
        Write-Warning "Could not save the details to '$LogPath': $($_.Exception.Message)"
    }
}

Write-Host "Script execution complete."
