## Define variables here

. ..\config.ps1

#Do Not Change
$PackageParent = 'Package\Automatic Packages'					#used to create a subfolder in Config Mgr for Packages
$ApplicationParent = 'Application\Automatic Applications'			#used to create a subfolder in Config Mgr for Applications
$CMPSSuppressFastNotUsedCheck = $true							#Likely doesn't need to be changed.. suppress messages from Config Manager cmdlets.. cleaner execution screen, doesn't affect outcome
$MaxPackageNameLength = 50										#Config Mgr limit for package names
$Versionpattern = '(?<=_).+?(?=_)'								#used to pull the version out of the winget file name (Name_Version_..._Locale.ext)
$Archpattern = '^(x86|x64|arm64|arm)$'							#used to pull the architecture out of the winget file name


#Tweakable as needed




## Helper functions

# Reads the first value for a key from a winget yaml manifest, with surrounding quotes removed.
function Get-YamlValue {
	param([string]$Path, [string]$Key)

	$match = Select-String -LiteralPath $Path -Pattern "^\s*(?:-\s+)?$([regex]::Escape($Key)):\s*(.+?)\s*$" | Select-Object -First 1
	if (-not $match) { return $null }

	$value = $match.Matches[0].Groups[1].Value
	if ($value.Length -ge 2 -and $value.StartsWith("'") -and $value.EndsWith("'")) {
		$value = $value.Substring(1, $value.Length - 2) -replace "''", "'"
	} elseif ($value.Length -ge 2 -and $value.StartsWith('"') -and $value.EndsWith('"')) {
		$value = $value.Substring(1, $value.Length - 2)
	}
	if ([string]::IsNullOrWhiteSpace($value)) { return $null }
	return $value.Trim()
}

# Silent switches winget would use when the manifest does not list any.
function Get-DefaultSilentArgument {
	param([string]$InstallerType)

	switch ($InstallerType) {
		{ $_ -in 'msi', 'wix' }	{ return '/qn /norestart' }
		'nullsoft'				{ return '/S' }
		'inno'					{ return '/VERYSILENT /SUPPRESSMSGBOXES /NORESTART /SP-' }
		'burn'					{ return '/quiet /norestart' }
		default					{ return $null }
	}
}

# Config Mgr package names are limited to 50 characters. Long winget file names are shortened
# to "<name> <version> <arch>" so the name stays unique per version and architecture.
function Get-CMPackageSafeName {
	param([string]$FileName, [string]$Version, [string]$Arch)

	if ($FileName.Length -le $MaxPackageNameLength) { return $FileName }

	$suffix = ''
	if ($Version) { $suffix += " $Version" }
	if ($Arch) { $suffix += " $Arch" }

	$namePart = ($FileName -split '_')[0]
	$room = $MaxPackageNameLength - $suffix.Length
	if ($room -lt 1) { return $FileName.Substring(0, $MaxPackageNameLength).Trim() }
	if ($namePart.Length -gt $room) { $namePart = $namePart.Substring(0, $room) }

	return ($namePart.Trim() + $suffix)
}

# Creates a device collection of machines that have the software installed but not the new version.
function New-YoinkDeviceCollection {
	param([string]$SourceName, [string]$Version, [string]$Arch)

	if (-not $Version) {
		Write-Warning "No version found for '$SourceName', skipping device collection."
		return
	}

	$truncPackagename = $SourceName -replace '\s*[\(_].*'
	if ($Arch) {
		$DCName = "$truncPackagename $Arch < $Version"
	} else {
		$DCName = "$truncPackagename < $Version"
	}

	if (Get-CMDeviceCollection -Name $DCName) {
		Write-Host "Device Collection '$DCName' already exists, skipping."
		return
	}

	New-CMDeviceCollection -Name $DCName -LimitingCollectionName "All Systems" -RefreshType Periodic -RefreshSchedule $Schedule | Out-Null

	# WQL escapes with backslash
	$wqlName = $truncPackagename -replace '\\', '\\' -replace "'", "\'"
	$wqlVersion = $Version -replace '\\', '\\' -replace "'", "\'"

	# Exclude devices that already have the new version in either the 32-bit or 64-bit inventory.
	# (Versions can't be compared numerically in WQL, so "not on the new version" is used instead of "<".)
	$ExcludeCurrent = "SMS_R_System.ResourceId not in (select SMS_G_System_ADD_REMOVE_PROGRAMS.ResourceID from SMS_G_System_ADD_REMOVE_PROGRAMS where SMS_G_System_ADD_REMOVE_PROGRAMS.DisplayName like '$wqlName%' and SMS_G_System_ADD_REMOVE_PROGRAMS.Version = '$wqlVersion') " +
					  "and SMS_R_System.ResourceId not in (select SMS_G_System_ADD_REMOVE_PROGRAMS_64.ResourceID from SMS_G_System_ADD_REMOVE_PROGRAMS_64 where SMS_G_System_ADD_REMOVE_PROGRAMS_64.DisplayName like '$wqlName%' and SMS_G_System_ADD_REMOVE_PROGRAMS_64.Version = '$wqlVersion')"

	# One rule per inventory table, so a device only needs the software in one of them to be included.
	foreach ($Table in 'SMS_G_System_ADD_REMOVE_PROGRAMS', 'SMS_G_System_ADD_REMOVE_PROGRAMS_64') {
		$Query = "select SMS_R_SYSTEM.ResourceID,SMS_R_SYSTEM.ResourceType,SMS_R_SYSTEM.Name,SMS_R_SYSTEM.SMSUniqueIdentifier,SMS_R_SYSTEM.ResourceDomainORWorkgroup,SMS_R_SYSTEM.Client from SMS_R_System " +
				 "inner join $Table on $Table.ResourceID = SMS_R_System.ResourceId " +
				 "where $Table.DisplayName like '$wqlName%' and $ExcludeCurrent"
		if ($Table -like '*_64') { $Bitness = '64-bit' } else { $Bitness = '32-bit' }
		$RuleName = "Devices with outdated $truncPackagename (not $Version, $Bitness)"
		Add-CMDeviceCollectionQueryMembershipRule -CollectionName $DCName -RuleName $RuleName -QueryExpression $Query
	}

	Invoke-CMCollectionUpdate -Name $DCName
	$CollectionToMove = Get-CMDeviceCollection -Name $DCName
	Move-CMObject -InputObject $CollectionToMove -FolderPath $MonthlyCollectionPath
}



## Locate the Config Mgr console (supports both the Configuration Manager and Endpoint Manager install folders)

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
	Write-Error "Microsoft Configuration Manager console not found. Install the console on this machine and try again."
	exit 1
}



# Get the current user's temporary directory
# This ensures the temporary files are stored in the user's specific temp folder,
# which is typically C:\Users\[current user]\AppData\Local\Temp
$Tempfolder1 = [System.IO.Path]::GetTempPath()

# Create a subfolder named 'Yoink4CM' within the user's temporary directory
# and then update $Tempfolder to point to this new subfolder.
$Tempfolder = Join-Path -Path $Tempfolder1 -ChildPath "Yoink4CM"
New-Item -Path $Tempfolder -ItemType Directory -Force | Out-Null # Out-Null to suppress output

# Clear out anything left behind by a previous run that didn't finish
Remove-Item -Path (Join-Path $Tempfolder '*') -Recurse -Force -ErrorAction SilentlyContinue

Set-Location $Tempfolder



## Determine month so we can download monthly, quarterly updates

$Month = (Get-Date -UFormat "%m")


## Download Monthly Updates


. "C:\Program Files\Yoink Software\Yoink4CM\monthly.ps1"


## Download Quarterly Updates

if ($Month -eq '01' -or $Month -eq '04' -or $Month -eq '07' -or $Month -eq '10') {

	. "C:\Program Files\Yoink Software\Yoink4CM\quarterly.ps1"

}



## Create monthly patch folder on network share
$folderdate = (Get-date -f "yyyy_MM")

$Monthlyfolder = $networkshare + $folderdate + "\"


New-Item -Path $Monthlyfolder -ItemType Directory -Force | Out-Null


#Set location to config manager and create new package folder for this month
$RestoreLocation = get-location
Import-Module (Join-Path $ConsoleBin 'ConfigurationManager.psd1')

set-location $Sitecode
$PackagePath = $PackageParent + "\" + $folderdate
$ApplicationPath = $ApplicationParent + "\" + $folderdate






if ($CreateDeviceCollections -eq "y") {

	$Schedule = New-CMSchedule -DurationInterval Days -DurationCount 0 -RecurInterval Days -RecurCount 7 	#For Device Collection Creation.. Update the membership weekly
    $TestingCollectionsParentPath = 'DeviceCollection'
    $TestingCollectionsFolderName = 'Testing Collections'
    $TestingCollectionsPath = "$TestingCollectionsParentPath\$TestingCollectionsFolderName"

    # 1. Check and create the primary "Testing Collections" folder
    if (-not (Test-Path -Path $TestingCollectionsPath)) {
        echo "Creating primary Device Collection folder: '$TestingCollectionsFolderName'"
        # New-CMFolder requires the parent path and the name of the new folder
        New-CMFolder -ParentFolderPath $TestingCollectionsParentPath -Name $TestingCollectionsFolderName | Out-Null
    }

    # Check and create the monthly sub folder using $folderdate
    $MonthlyCollectionPath = "$TestingCollectionsPath\$folderdate"
    if (-not (Test-Path -Path $MonthlyCollectionPath)) {
        echo "Creating monthly Device Collection sub folder: '$folderdate'"
        # The parent path for the subfolder is the "Testing Collections" folder
        New-CMFolder -ParentFolderPath $TestingCollectionsPath -Name $folderdate | Out-Null
    }
}



if (Test-Path -Path $PackageParent) {

} else {
	echo 'Need to make Automatic Updates package folder!'
	 New-CMFolder -ParentFolderPath 'Package' -Name 'Automatic Packages'
}

if (Test-Path -Path $PackagePath) {

} else {
	echo 'Need to make monthly package folder!'
	 New-CMFolder -ParentFolderPath 'Package\Automatic Packages' -Name $folderdate
}

if (Test-Path -Path $ApplicationParent) {

} else {
	echo 'Need to make Automatic Updates application folder!'
	 New-CMFolder -ParentFolderPath 'Application' -Name 'Automatic Applications'
}


if (Test-Path -Path $ApplicationPath) {

} else {
	echo 'Need to make monthly application folder!'
	 New-CMFolder -ParentFolderPath 'Application\Automatic Applications' -Name $folderdate
}

Set-Location $RestoreLocation




## Copy files to share

$files = Get-ChildItem -LiteralPath $Tempfolder -Filter *.yaml -File 			# There's 1 yaml per package.. get its filename

foreach ($file in $files) {
	# Reset per-package values so nothing carries over from the previous package
	$SilentArgument = $null
	$InstallerType = $null
	$SilentInstaller = $null
	$version = $null
	$Arch = $null
	$Installer = $null

	$Filename2 = $file.BaseName									# Name without .yaml extension
	$Newfolder = $Monthlyfolder + $Filename2

	New-Item -ItemType Directory -Force -Path $Newfolder | Out-Null		# Create package folder on share

	# Copy only the files whose name exactly matches this package (no wildcards, so [ ] in names are safe)
	Get-ChildItem -LiteralPath $Tempfolder -File | Where-Object { $_.BaseName -eq $Filename2 } | Copy-Item -Destination $Newfolder

	# Find the installer for this package
	foreach ($Extension in '.exe', '.msi', '.msix', '.msixbundle', '.appx', '.appxbundle') {
		$Candidate = Join-Path $Newfolder ($Filename2 + $Extension)
		if (Test-Path -LiteralPath $Candidate) {
			$Installer = Get-Item -LiteralPath $Candidate
			break
		}
	}
	if (-not $Installer) {
		Write-Warning "No supported installer found for '$Filename2', skipping."
		""
		continue
	}

	# Read install details from the yaml manifest
	$InstallerType = Get-YamlValue -Path $file.FullName -Key 'InstallerType'
	$SilentArgument = Get-YamlValue -Path $file.FullName -Key 'Silent'

	$Packagename = $Installer.Name
	$Rounded = [Math]::Max(1, [Math]::Round($Installer.Length / 1MB))

	$version = [regex]::Matches($Packagename, $Versionpattern).Value | Select -First 1
	if (-not $version) {
		$version = Get-YamlValue -Path $file.FullName -Key 'PackageVersion'
	}
	$Arch = ($Filename2 -split '_') | Where-Object { $_ -match $Archpattern } | Select -First 1

	## Work out the silent install command line (before switching to the site drive)

	if ($Installer.Extension -eq '.exe') {
		if (-not $SilentArgument) {
			$SilentArgument = Get-DefaultSilentArgument -InstallerType $InstallerType
		}
		if (-not $SilentArgument) {
			Write-Warning "No silent install switches found for '$Packagename' (installer type '$InstallerType'). Files were copied to $Newfolder but no package was created."
			""
			continue
		}
		$SilentInstaller = '"' + $Packagename + '" ' + $SilentArgument
	} elseif ($Installer.Extension -eq '.msi') {
		if (-not $SilentArgument) {
			$SilentArgument = '/qn /norestart'
		}
		$SilentInstaller = 'msiexec /i "' + $Packagename + '" ' + $SilentArgument
	}

	set-location $Sitecode
	Start-Sleep -Seconds 2

	try {

		## .exe -> Package

		if ($Installer.Extension -eq '.exe') {

			$CMPackageName = Get-CMPackageSafeName -FileName $Packagename -Version $version -Arch $Arch

			if ($CMPackageName.Length -lt 49) {
				$Programname = $CMPackageName
			} else {
				$Programname = $CMPackageName.SubString(0, 48)
			}

			$sharepath = $Newfolder + '\'

			$testpackage = Get-CMPackage -Name $CMPackageName -ErrorAction SilentlyContinue
			if ($testpackage) {
				Write-Host "Package '$CMPackageName' already exists, skipping."
			} else {
				$PackageArgs = @{
					Name        = $CMPackageName
					Language    = 'English'
					Path        = $sharepath
					Description = "Automated by Yoink4CM"
				}
				if ($version) { $PackageArgs.Version = $version }
				New-CMPackage @PackageArgs | Out-Null

				$app = Get-CMPackage -Name $CMPackageName
				if (-not $app) {
					Write-Warning "Package '$CMPackageName' could not be created, skipping."
					continue
				}

				New-CMProgram -PackageName $CMPackageName -StandardProgramName $Programname -DiskSpaceRequirement $Rounded -DiskSpaceUnit MB -DriveMode RunWithUnc -Duration 120 -ProgramRunType WhetherOrNotUserIsLoggedOn -RunMode RunWithAdministrativeRights -RunType Hidden -CommandLine $SilentInstaller | Out-Null
				Set-CMProgram -InputObject $app -ProgramName $Programname -StandardProgram -EnableTaskSequence $True
				Move-CMObject -FolderPath $PackagePath -InputObject $app
				if ($DistributionPointGroup) { Start-CMContentDistribution -PackageName $CMPackageName -DistributionPointGroupName $DistributionPointGroup }

				if ($DeviceCollectionID.Length -eq 8) {
					New-CMPackageDeployment -CollectionID $DeviceCollectionID -StandardProgram -ProgramName $Programname -PackageName $CMPackageName -DeployPurpose Available -ScheduleEvent AsSoonAsPossible -FastNetworkOption DownloadContentFromDistributionPointAndRunLocally -SlowNetworkOption DownloadContentFromDistributionPointAndLocally
				}

				if ($CreateDeviceCollections -eq "y") {
					New-YoinkDeviceCollection -SourceName $Packagename -Version $version -Arch $Arch
				}
			}
		}

		## .msi / .msix / .appx -> Application

		else {

			$sharepath = $Newfolder + '\' + $Packagename

			$testapp = Get-CMApplication -Name $Packagename -ErrorAction SilentlyContinue
			if ($testapp) {
				Write-Host "Application '$Packagename' already exists, skipping."
			} else {
				$ApplicationArgs = @{
					Name        = $Packagename
					AutoInstall = $True
					Description = "Automated by Yoink4CM"
				}
				if ($version) { $ApplicationArgs.SoftwareVersion = $version }
				New-CMApplication @ApplicationArgs | Out-Null

				if ($Installer.Extension -eq '.msi') {
					Add-CMMsiDeploymentType -ApplicationName $Packagename -DeploymentTypeName $Packagename -ContentLocation $sharepath -Comment "Automated by Yoink4CM" -InstallCommand $SilentInstaller -EstimatedRuntimeMins 60 -InstallationBehaviorType "InstallForSystem" -LogonRequirementType "WhetherOrNotUserLoggedOn" -MaximumRuntimeMins 120 -Force | Out-Null
				} else {
					Add-CMWindowsAppxDeploymentType -ApplicationName $Packagename -DeploymentTypeName $Packagename -ContentLocation $sharepath -Comment "Automated by Yoink4CM" -Force | Out-Null
				}

				$app = Get-CMApplication -Name $Packagename
				if (-not $app) {
					Write-Warning "Application '$Packagename' could not be created, skipping."
					continue
				}

				Move-CMObject -FolderPath $ApplicationPath -InputObject $app
				if ($DistributionPointGroup) { Start-CMContentDistribution -ApplicationName $Packagename -DistributionPointGroupName $DistributionPointGroup }

				if ($DeviceCollectionID.Length -eq 8) {
					New-CMApplicationDeployment -ApplicationName $Packagename -CollectionID $DeviceCollectionID -DeployAction Install -DeadlineDateTime (get-date) -DeployPurpose Available -UserNotification DisplaySoftwareCenterOnly
				}

				if ($CreateDeviceCollections -eq "y") {
					New-YoinkDeviceCollection -SourceName $Packagename -Version $version -Arch $Arch
				}
			}
		}
	}
	finally {
		""
		Set-Location $RestoreLocation
	}
}



## Clean up downloaded files (absolute path, so it never depends on the current location)

Set-Location $Tempfolder1
Remove-Item -Path (Join-Path $Tempfolder '*') -Recurse -Force -ErrorAction SilentlyContinue


Stop-Process -Name "Microsoft.ConfigurationManagement" -ErrorAction SilentlyContinue

Start-Process -FilePath (Join-Path $ConsoleBin "Microsoft.ConfigurationManagement.exe") -WorkingDirectory $ConsoleBin
