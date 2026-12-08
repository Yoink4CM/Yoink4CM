param (
    # Every file dropped on the shortcut (several can be dropped at once)
    [Parameter(Mandatory=$false, ValueFromRemainingArguments=$true)]
    [string[]]$FilePath
)

$OSImageParent = 'OperatingSystemImage\Automatic Uploads'
$OSImageConsolePath = 'Software Library > Operating Systems > Operating System Images > Automatic Uploads'
$CMPSSuppressFastNotUsedCheck = $true

# Show the error and wait for Enter, so the window doesn't close before it can be read
function Stop-WithError {
    param([string]$Message)

    Write-Host "`nERROR: $Message" -ForegroundColor Red
    Read-Host "`nPress Enter to exit"
    exit 1
}

$Files = @($FilePath | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } | ForEach-Object { (Resolve-Path -LiteralPath $_).Path })
if ($Files.Count -eq 0) {
    Write-Host "Error: No valid file detected. Drop one or more .wim files on the shortcut." -ForegroundColor Red
    Read-Host -Prompt "`nPress Enter to exit"
    exit
}

# Yoink4CM integration check
$configPath = "C:\Program Files\Yoink Software\config.ps1"
if (-not (Test-Path -Path $configPath)) {
    Stop-WithError "Yoink4CM must be integrated with Configuration Manager console first."
}
. $configPath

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


# --- PHASE 1: ELEVATED DATA EXTRACTION (one admin prompt for all files) ---
$tempDataPath = "$env:TEMP\wim_metadata.json"
if (Test-Path $tempDataPath) { Remove-Item $tempDataPath }

Write-Host "Requesting Admin permission to inspect WIM metadata..." -ForegroundColor Cyan

$adminScript = {
    param($paths, $outputPath)
    $results = foreach ($path in $paths) {
        try {
            Import-Module Dism -ErrorAction Stop
            # -ErrorAction Stop: Get-WindowsImage errors don't reach the catch otherwise
            $image = Get-WindowsImage -ImagePath $path -Index 1 -ErrorAction Stop
            if (-not $image.ImageName -or -not $image.Version) {
                throw 'The image has no name or version.'
            }
            @{ Path = $path; Name = $image.ImageName; Version = $image.Version; Success = $true }
        } catch {
            @{ Path = $path; Success = $false; Error = $_.Exception.Message }
        }
    }
    ConvertTo-Json -InputObject @($results) | Set-Content -Path $outputPath
}

# Launch secondary process as Admin. The command is passed encoded so paths with quotes or apostrophes work.
$PathList = ($Files | ForEach-Object { "'" + ($_ -replace "'", "''") + "'" }) -join ','
$Command = "& { $adminScript } @($PathList) '$($tempDataPath -replace "'", "''")'"
$Encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($Command))
try {
    Start-Process powershell -Verb RunAs -Wait -ArgumentList "-NoProfile -EncodedCommand $Encoded" -ErrorAction Stop
} catch {
    Stop-WithError "Admin elevation was cancelled or failed."
}

if (-not (Test-Path $tempDataPath)) {
    Stop-WithError "Admin elevation was cancelled or failed."
}
# ForEach-Object unrolls the array (Windows PowerShell returns a JSON array as one object)
$wimMetadata = @(Get-Content $tempDataPath -Raw | ConvertFrom-Json | ForEach-Object { $_ })
Remove-Item $tempDataPath # Cleanup


# --- PHASE 2: UPLOAD EACH IMAGE (user context) ---
$RestoreLocation = Get-Location
Import-Module (Join-Path $ConsoleBin 'ConfigurationManager.psd1')

$Results = @()
foreach ($Meta in $wimMetadata) {
    $fileName = Split-Path -Leaf $Meta.Path
    Write-Host "`n================ $fileName ================" -ForegroundColor Yellow
    try {
        if (-not $Meta.Success) {
            throw "Could not read the WIM: $($Meta.Error)"
        }
        $wimName = "$($Meta.Name)".Trim()
        $wimVersion = "$($Meta.Version)".Trim()
        if (-not $wimName -or -not $wimVersion) {
            throw "The WIM has no image name or version, so it can't be uploaded."
        }
        Write-Host "Metadata retrieved: $wimName ($wimVersion)" -ForegroundColor Green

        $FullName = "$wimName ($wimVersion)"

        Set-Location "$Sitecode"
        try {
            # Skip images that are already in Configuration Manager, before copying anything to the share
            if (Get-CMOperatingSystemImage -Name $FullName -ErrorAction SilentlyContinue) {
                Write-Host "OS Image '$FullName' already exists in Configuration Manager, skipping." -ForegroundColor Yellow
                Write-Host "Look for it in: $OSImageConsolePath (press F5 to refresh if it isn't shown)" -ForegroundColor Cyan
                $Results += [PSCustomObject]@{ File = $fileName; Result = 'Already in Configuration Manager' }
                continue
            }
        } finally {
            Set-Location $RestoreLocation
        }

        # Define destination on share
        $NewFolder = Join-Path $networkshare ("OS_Images\" + $wimName.Replace(" ","_") + "\" + $wimVersion)
        if (-not (Test-Path -Path $NewFolder)) {
            New-Item -Path $NewFolder -ItemType Directory -Force | Out-Null
        }

        Write-Host "Copying WIM to network share..." -ForegroundColor Gray
        Copy-Item -LiteralPath $Meta.Path -Destination $NewFolder -Force
        $ContentPath = Join-Path $NewFolder $fileName

        Set-Location "$Sitecode"
        try {
            Write-Host "Creating OS Image in Configuration Manager..." -ForegroundColor Green
            $objImage = New-CMOperatingSystemImage -Name $FullName -Path $ContentPath -Version $wimVersion -Description "Automated upload via Yoink4CM"

            # The path is relative to the site drive, which is the current location
            if (-not (Test-Path -Path $OSImageParent)) {
                New-CMFolder -ParentFolderPath "OperatingSystemImage" -Name "Automatic Uploads" | Out-Null
            }
            Move-CMObject -FolderPath $OSImageParent -InputObject $objImage

            if ($DistributionPointGroup) {
                Write-Host "Distributing to $DistributionPointGroup..." -ForegroundColor Gray
                Start-CMContentDistribution -OperatingSystemImageName $FullName -DistributionPointGroupName $DistributionPointGroup
            }
        } finally {
            Set-Location $RestoreLocation
        }

        Write-Host "`nCreated OS Image '$FullName'." -ForegroundColor Green
        Write-Host "Find it in: $OSImageConsolePath (press F5 to refresh if it isn't shown)" -ForegroundColor Cyan
        $Results += [PSCustomObject]@{ File = $fileName; Result = 'Created' }
    } catch {
        Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
        $Results += [PSCustomObject]@{ File = $fileName; Result = "Not created: $($_.Exception.Message)" }
    }
}

if ($wimMetadata.Count -gt 1) {
    Write-Host "`n--- Summary ---" -ForegroundColor Yellow
    $Results | Format-Table -AutoSize -Wrap | Out-Host
}

Read-Host -Prompt "`nPress Enter to exit"
