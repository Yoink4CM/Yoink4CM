param (
    # The extracted ISO folder dropped on the shortcut. If nothing is dropped, the folders next to this script are searched.
    [Parameter(Mandatory=$false, ValueFromRemainingArguments=$true)]
    [string[]]$FolderPath
)

$OSUPConsolePath = 'Software Library > Operating Systems > Operating System Upgrade Packages > Automatic Uploads'
$CMPSSuppressFastNotUsedCheck = $true

# Show the error and wait for Enter, so the window doesn't close before it can be read
function Stop-WithError {
    param([string]$Message)

    Write-Host "`nERROR: $Message" -ForegroundColor Red
    Read-Host "`nPress Enter to exit"
    exit 1
}

$isoFolder = $null
$Dropped = @($FolderPath | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Container) })
if ($Dropped.Count -gt 1) {
    Write-Host "Only one ISO folder is uploaded at a time; using $($Dropped[0])." -ForegroundColor Yellow
}
if ($Dropped.Count -gt 0) {
    $isoFolder = Get-Item -LiteralPath $Dropped[0]
    if (-not (Test-Path -LiteralPath (Join-Path $isoFolder.FullName "setup.exe"))) {
        Stop-WithError "'$($isoFolder.FullName)' doesn't contain setup.exe. Drop the extracted Windows ISO folder."
    }
} else {
    $isoFolder = Get-ChildItem -LiteralPath $PSScriptRoot -Directory | Where-Object {
        Test-Path (Join-Path $_.FullName "setup.exe")
    } | Select-Object -First 1
}

if (-not $isoFolder) {
    Stop-WithError "Could not find a folder containing 'setup.exe'. Drop the extracted Windows ISO folder on the shortcut, or put it in $PSScriptRoot."
}

# Media can contain install.wim or install.esd
$FilePath = $null
foreach ($ImageFile in 'install.wim', 'install.esd') {
    $Candidate = Join-Path $isoFolder.FullName "sources\$ImageFile"
    if (Test-Path -LiteralPath $Candidate) {
        $FilePath = $Candidate
        break
    }
}

if ($FilePath) {

    $tempDataPath = "$env:TEMP\wim_metadata.json"
    if (Test-Path $tempDataPath) { Remove-Item $tempDataPath }


    Write-Host "Requesting Admin permission to inspect WIM metadata..." -ForegroundColor Cyan

    $adminScript = {
        param($path, $outputPath)
        try {
            Import-Module Dism -ErrorAction Stop

            # -ErrorAction Stop: Get-WindowsImage errors don't reach the catch otherwise
            $images = @(Get-WindowsImage -ImagePath $path -ErrorAction Stop)
            if ($images.Count -eq 0) { throw 'The image file contains no images.' }
            $detail = Get-WindowsImage -ImagePath $path -Index $images[0].ImageIndex -ErrorAction Stop

            # Upgrade media usually holds several editions ("Windows 11 Home", "Windows 11 Pro", ...),
            # so name the package after the words every edition has in common ("Windows 11").
            $names = @($images | ForEach-Object { "$($_.ImageName)".Trim() } | Where-Object { $_ })
            if ($names.Count -eq 0) { throw 'The images have no names.' }
            $words = $names[0] -split '\s+'
            $common = $words.Count
            foreach ($name in $names) {
                $other = $name -split '\s+'
                $i = 0
                while ($i -lt $common -and $i -lt $other.Count -and $other[$i] -eq $words[$i]) { $i++ }
                $common = $i
            }
            if ($common -gt 0) { $commonName = ($words[0..($common - 1)] -join ' ') } else { $commonName = $names[0] }

            if (-not $detail.Version) { throw 'The image has no version.' }
            $data = @{
                Name    = $commonName
                Version = $detail.Version
                Success = $true
            }
        } catch {
            $data = @{ Success = $false; Error = $_.Exception.Message }
        }
        $data | ConvertTo-Json | Set-Content -Path $outputPath
    }

    # Launch secondary process as Admin. The command is passed encoded so paths with quotes or apostrophes work.
    $Command = "& { $adminScript } '$($FilePath -replace "'", "''")' '$($tempDataPath -replace "'", "''")'"
    $Encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($Command))
    try {
        Start-Process powershell -Verb RunAs -Wait -ArgumentList "-NoProfile -EncodedCommand $Encoded" -ErrorAction Stop
    } catch {
        Stop-WithError "Admin elevation was cancelled or failed."
    }

    if (-not (Test-Path $tempDataPath)) {
        Stop-WithError "Admin elevation was cancelled or failed."
    }
    $wimMetadata = Get-Content $tempDataPath -Raw | ConvertFrom-Json
    Remove-Item $tempDataPath

    if (-not $wimMetadata.Success) {
        Stop-WithError "Could not read $(Split-Path -Leaf $FilePath): $($wimMetadata.Error)"
    }
    $wimName = "$($wimMetadata.Name)".Trim()
    $wimVersion = "$($wimMetadata.Version)".Trim()
    if (-not $wimName -or -not $wimVersion) {
        Stop-WithError "The image has no name or version, so it can't be uploaded."
    }
    Write-Host "Success! Metadata retrieved: $wimName ($wimVersion)" -ForegroundColor Green

    # Yoink4CM integration check
    $configPath = "C:\Program Files\Yoink Software\config.ps1"
    if (-not (Test-Path -Path $configPath)) {
        Stop-WithError "Yoink4CM must be integrated first."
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

    # Define destination on share
    $cleanName = $wimName.Replace(" ","_")
    $NewFolder = Join-Path $networkshare ("OSUP\" + $cleanName + "\" + $wimVersion)

    $FullName = "$wimName ($wimVersion) Upgrade"

    $RestoreLocation = Get-Location
    Import-Module (Join-Path $ConsoleBin 'ConfigurationManager.psd1')

    # Skip upgrade packages that are already in Configuration Manager, before copying anything to the share.
    # (Older consoles name the cmdlet Get-CMOperatingSystemInstaller.)
    $GetUpgradeCmd = Get-Command Get-CMOperatingSystemUpgradePackage, Get-CMOperatingSystemInstaller -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($GetUpgradeCmd) {
        Set-Location "$Sitecode"
        $Existing = & $GetUpgradeCmd -Name $FullName -ErrorAction SilentlyContinue
        Set-Location $RestoreLocation
        if ($Existing) {
            Write-Host "Upgrade package '$FullName' already exists in Configuration Manager, skipping." -ForegroundColor Yellow
            Write-Host "Look for it in: $OSUPConsolePath (press F5 to refresh if it isn't shown)" -ForegroundColor Cyan
            Read-Host -Prompt "`nPress Enter to exit"
            exit
        }
    }

    if (-not (Test-Path -Path $NewFolder)) {
        Write-Host "Creating directory: $NewFolder" -ForegroundColor Gray
        New-Item -Path $NewFolder -ItemType Directory -Force | Out-Null
    }

    Write-Host "Copying $FullName Package to network share..." -ForegroundColor Gray
    # Copy the ISO folder contents
    Copy-Item -Path "$($isoFolder.FullName)\*" -Destination $NewFolder -Recurse -Force


    Set-Location "$Sitecode"


    Write-Host "Creating OS Upgrade Package in Configuration Manager..." -ForegroundColor Green

    $objPackage = New-CMOperatingSystemUpgradePackage -Name $FullName -Path $NewFolder -Version $wimVersion -Description "Automated OSUP upload via Yoink4CM"

    # Move to Folder (the path is relative to the site drive, which is the current location)
    $OSUPParent = 'OperatingSystemInstaller\Automatic Uploads'
    if (-not (Test-Path -Path "$OSUPParent")) {
        New-CMFolder -ParentFolderPath "OperatingSystemInstaller" -Name "Automatic Uploads" | Out-Null
    }
    Move-CMObject -FolderPath $OSUPParent -InputObject $objPackage

    if ($DistributionPointGroup) {
        Write-Host "Distributing to $DistributionPointGroup..." -ForegroundColor Gray
        Start-CMContentDistribution  -OperatingSystemInstallerName $FullName -DistributionPointGroupName $DistributionPointGroup
    }

    Set-Location $RestoreLocation
    Write-Host "`nCreated upgrade package '$FullName'." -ForegroundColor Green
    Write-Host "Find it in: $OSUPConsolePath (press F5 to refresh if it isn't shown)" -ForegroundColor Cyan

} else {
    Write-Host "Error: install.wim or install.esd not found in $($isoFolder.FullName)\sources" -ForegroundColor Red
}

Read-Host -Prompt "`nPress Enter to exit"
