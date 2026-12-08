param (
    # Every file dropped on the shortcut (several can be dropped at once)
    [Parameter(Mandatory=$false, ValueFromRemainingArguments=$true)]
    [string[]]$FilePath
)

$PackageParent = 'Package\Automatic Packages'
$PackageConsolePath = 'Software Library > Application Management > Packages > Automatic Packages'
$CMPSSuppressFastNotUsedCheck = $true

# Show the error and wait for Enter, so the window doesn't close before it can be read
function Stop-WithError {
    param([string]$Message)

    Write-Host "`nERROR: $Message" -ForegroundColor Red
    Read-Host "`nPress Enter to exit"
    exit 1
}

# Creates one Package from one installer. Throws if it can't be created; the next file is still processed.
function Publish-AutoPackage {
    param([string]$FilePath)

    $fileName = Split-Path -Leaf $FilePath
    $directory = Split-Path -Parent $FilePath

    $info = (Get-Item -LiteralPath $FilePath).VersionInfo
    $ProductName = $info.ProductName
    $ProductVersion = $info.ProductVersion

    # Ask until something is entered, since the package can't be created without them
    while ([string]::IsNullOrWhiteSpace($ProductName)) {
        $ProductName = Read-Host -Prompt "`nProduct name is missing. Please enter one"
    }
    $ProductName = $ProductName.Trim()

    while ([string]::IsNullOrWhiteSpace($ProductVersion)) {
        $ProductVersion = Read-Host -Prompt "`nProduct version is missing. Please enter one"
    }
    $ProductVersion = $ProductVersion.Trim()

    Write-Host "Product Name: " $ProductName
    Write-Host "Version: " $ProductVersion

    # Size of what will be copied to the share (see the copy step below)
    if ($script:CopyWholeFolder) {
        $Round = [Math]::Round((Get-ChildItem -LiteralPath $PSScriptRoot -Recurse -File | Measure-Object Length -Sum).Sum / 1MB)
    } else {
        $Round = [Math]::Round((Get-Item -LiteralPath $FilePath).Length / 1MB)
    }
    Write-Host "Estimated file size in MB: " $Round


    $Yaml = $fileName -replace "\.exe$", ".yaml"
    $yamlPath = Join-Path -Path $directory -ChildPath $Yaml

    $foundSilentParams = $false
    $finalCommand = ""

    if (Test-Path -LiteralPath $yamlPath) {
        Write-Host "Found config file: $Yaml" -ForegroundColor Cyan

		$lines = (Get-Content -LiteralPath $yamlPath -Raw) -split '\r?\n'
		$silentLine = $lines | Where-Object { $_ -match "^\s*Silent:" } | Select-Object -First 1

        if ($silentLine) {
			$installParams = ($silentLine -replace "^\s*Silent:\s*", "").Trim()
			$finalCommand = "$fileName $installParams"
			$foundSilentParams = $true
			Write-Host "Extracted silent parameters: $installParams" -ForegroundColor Green
		}
    }

    # If YAML doesn't exist or doesn't contain the "Silent:" line, fall back to manual prompt
    if (-not $foundSilentParams) {
        $commandString = $fileName + " "
        Write-Host "`n--- Command Preview ---" -ForegroundColor Green
        Write-Host $commandString
        Write-Host "`nModify the command below if needed (or just press Enter to accept)"
        Write-Host "'$commandString' is already included. Just add necessary switches."
        $userInput = Read-Host -Prompt "> "
        $finalCommand = $commandString + $userInput
    }

    Write-Host "`nFinal Command: $finalCommand" -ForegroundColor Green
    Write-Host "-----------------------"

    # Config Mgr limits package names to 50 characters; program names are kept to 48
    $PackageName = $ProductName
    if ($PackageName.Length -gt 50) {
        $PackageName = $PackageName.Substring(0, 50).Trim()
        Write-Host "Product name is longer than 50 characters. Package will be named: $PackageName" -ForegroundColor Yellow
    }
    $ProgramName = $PackageName
    if ($ProgramName.Length -gt 48) {
        $ProgramName = $ProgramName.Substring(0, 48).Trim()
    }

    $NewFolder = $networkshare + $ProductName + "\"

    if (Test-Path -Path $NewFolder) {
        throw "$ProductName already exists on your share: $NewFolder"
    }

    New-Item -Path $NewFolder -ItemType Directory -Force | Out-Null

    $ExcludeList = @("__auto_package.ps1", "__Drop Apps Here.lnk")
    if ($script:CopyWholeFolder) {
        # Copy everything in the Auto Package folder (except this script and its shortcut), keeping subfolders
        Get-ChildItem -LiteralPath $PSScriptRoot -Force | Where-Object { $ExcludeList -notcontains $_.Name } | Copy-Item -Destination $NewFolder -Recurse -Force
    } else {
        # Copy only this installer rather than everything next to it
        Copy-Item -LiteralPath $FilePath -Destination $NewFolder -Force
    }

    $RestoreLocation = Get-Location
    Set-Location $Sitecode
    try {
        # The Automatic Packages folder is normally made by Yoink4CM; create it if Auto Package runs first
        if (-not (Test-Path -Path $PackageParent)) {
            New-CMFolder -ParentFolderPath 'Package' -Name 'Automatic Packages' | Out-Null
        }

        $testpackage = Get-CMPackage -Name $PackageName -ErrorAction SilentlyContinue
        if ($testpackage) {
            Write-Host "Package $PackageName already exists, skipping." -ForegroundColor Yellow
            Write-Host "Look for it in: $PackageConsolePath (press F5 to refresh if it isn't shown)" -ForegroundColor Cyan
            $script:Outcome = "Already in Configuration Manager"
            return
        }

        New-CMPackage -Name $PackageName -Language English -version $ProductVersion -Path $NewFolder -Description "Automated by Yoink4CM" | Out-Null
        New-CMProgram -PackageName $PackageName -StandardProgramName $ProgramName -DiskSpaceRequirement $Round -DiskSpaceUnit MB -DriveMode RunWithUnc -Duration 120 -ProgramRunType whetherOrNotUserIsLoggedOn -RunMode RunWithAdministrativeRights -RunType Hidden -CommandLine $finalCommand | Out-Null
        $app = Get-CMPackage -Name $PackageName
        Set-CMProgram -InputObject $app -ProgramName $ProgramName -StandardProgram -EnableTaskSequence $True
        Move-CMObject -FolderPath $PackageParent -InputObject $app
        if ($DistributionPointGroup) { Start-CMContentDistribution -PackageName $PackageName -DistributionPointGroupName $DistributionPointGroup }

        if ($DeviceCollectionID.Length -eq 8) {
            New-CMPackageDeployment -CollectionID $DeviceCollectionID -StandardProgram -ProgramName $ProgramName -PackageName $PackageName -DeployPurpose Available -ScheduleEvent AsSoonAsPossible -FastNetworkOption DownloadContentFromDistributionPointAndRunLocally -SlowNetworkOption DownloadContentFromDistributionPointAndLocally | Out-Null
        }

        Write-Host "`nCreated Package '$PackageName' ($($app.PackageID))." -ForegroundColor Green
        Write-Host "Find it in: $PackageConsolePath (press F5 to refresh if it isn't shown)" -ForegroundColor Cyan
    } finally {
        Set-Location $RestoreLocation
    }
}


$Files = @($FilePath | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) })
if ($Files.Count -eq 0) {
    Write-Host "Error: No valid file detected. Drop one or more installers on the shortcut." -ForegroundColor Red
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
Import-Module (Join-Path $ConsoleBin 'ConfigurationManager.psd1')

# Extra files in the Auto Package folder belong with the installer, so the whole folder is copied.
# That only makes sense for a single installer dropped from the Auto Package folder itself.
$script:CopyWholeFolder = $false
if ($Files.Count -eq 1 -and (Split-Path -Parent (Resolve-Path -LiteralPath $Files[0]).Path).TrimEnd('\') -eq $PSScriptRoot.TrimEnd('\')) {
    $script:CopyWholeFolder = $true
} elseif ($Files.Count -gt 1) {
    Write-Host "$($Files.Count) files dropped. Each one becomes its own Package, and only the installer itself is copied to the share." -ForegroundColor Yellow
} else {
    Write-Host "The installer is not in the Auto Package folder, so only the installer is copied to the share." -ForegroundColor Yellow
}

$Results = @()
foreach ($File in $Files) {
    Write-Host "`n================ $(Split-Path -Leaf $File) ================" -ForegroundColor Yellow
    $script:Outcome = 'Created'
    try {
        Publish-AutoPackage -FilePath $File
        $Results += [PSCustomObject]@{ File = (Split-Path -Leaf $File); Result = $script:Outcome }
    } catch {
        Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
        $Results += [PSCustomObject]@{ File = (Split-Path -Leaf $File); Result = "Not created: $($_.Exception.Message)" }
    }
}

if ($Files.Count -gt 1) {
    Write-Host "`n--- Summary ---" -ForegroundColor Yellow
    $Results | Format-Table -AutoSize -Wrap | Out-Host
}

Read-Host -Prompt "`nPress Enter to exit"
