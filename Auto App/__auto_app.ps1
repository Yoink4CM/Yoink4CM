param (
    # Every file dropped on the shortcut (several can be dropped at once)
    [Parameter(Mandatory=$false, ValueFromRemainingArguments=$true)]
    [string[]]$FilePath
)

$ApplicationParent = 'Application\Automatic Applications'		#used to create a subfolder in Config Mgr for Applications
$ApplicationConsolePath = 'Software Library > Application Management > Applications > Automatic Applications'
$CMPSSuppressFastNotUsedCheck = $true							#Likely doesn't need to be changed.. suppress messages from Config Manager cmdlets.. cleaner execution screen, doesn't affect outcome

# Show the error and wait for Enter, so the window doesn't close before it can be read
function Stop-WithError {
    param([string]$Message)

    Write-Host "`nERROR: $Message" -ForegroundColor Red
    Read-Host "`nPress Enter to exit"
    exit 1
}

# Creates one Application from one MSI. Throws if the MSI can't be used; the next file is still processed.
function Publish-AutoApp {
    param([string]$FilePath)

    $fileName = Split-Path -Leaf $FilePath
	$directory = Split-Path -Parent $FilePath
	$ProductInfo = @{}

    try {
        $windowsInstaller = New-Object -ComObject WindowsInstaller.Installer
        # Open database in Read-Only mode (0)
        $database = $windowsInstaller.GetType().InvokeMember("OpenDatabase", "InvokeMethod", $null, $windowsInstaller, @($FilePath, 0))

        # --- MSI INSTALLATION PARAMETERS EXTRACTION ---

		Write-Host "--- Product Information ---" -ForegroundColor Green
		$PropertiesToGet = @("ProductName", "ProductVersion", "Manufacturer", "ProductCode")

		foreach ($Prop in $PropertiesToGet) {
			$view = $database.GetType().InvokeMember("OpenView", "InvokeMethod", $null, $database, @("SELECT Value FROM Property WHERE Property = '$Prop'"))
			$view.GetType().InvokeMember("Execute", "InvokeMethod", $null, $view, $null)
			$record = $view.GetType().InvokeMember("Fetch", "InvokeMethod", $null, $view, $null)

			if ($record) {
				$val = $record.GetType().InvokeMember("StringData", "GetProperty", $null, $record, @(1))
				# Save the value into the Hash Table using the Property name as the Key
				$ProductInfo[$Prop] = $val
				Write-Host "$($Prop): $val" -ForegroundColor White
			}
		}

        Write-Host "`n--- MSI Property Table ---" -ForegroundColor Green

        # Query for ALL properties, then filter for "Public" ones (All Caps)
        $view = $database.GetType().InvokeMember("OpenView", "InvokeMethod", $null, $database, @("SELECT Property, Value FROM Property"))
        $view.GetType().InvokeMember("Execute", "InvokeMethod", $null, $view, $null)

        while ($record = $view.GetType().InvokeMember("Fetch", "InvokeMethod", $null, $view, $null)) {
            $propName = $record.GetType().InvokeMember("StringData", "GetProperty", $null, $record, @(1))
            $propVal  = $record.GetType().InvokeMember("StringData", "GetProperty", $null, $record, @(2))

            # Regex: Only show properties that are entirely Uppercase (Public Properties)
            if ($propName -cmatch '^[A-Z0-9_]+$') {
                Write-Host "$($propName): " -NoNewline -ForegroundColor White
                Write-Host $propVal -ForegroundColor DarkGray
            }
        }
    } catch {
        Write-Host "Warning: Could not extract MSI metadata. Ensure the file is a valid MSI." -ForegroundColor DarkYellow
    }

    # Ask until something is entered, since the share folder and application are named from these
    while ([string]::IsNullOrWhiteSpace($ProductInfo.ProductName)) {
        $ProductInfo.ProductName = Read-Host -Prompt "`nProduct name is missing. Please enter one"
    }
    $ProductInfo.ProductName = $ProductInfo.ProductName.Trim()

    while ([string]::IsNullOrWhiteSpace($ProductInfo.ProductVersion)) {
        $ProductInfo.ProductVersion = Read-Host -Prompt "`nProduct version is missing. Please enter one"
    }
    $ProductInfo.ProductVersion = $ProductInfo.ProductVersion.Trim()


	$Yaml = $fileName -replace "\.msi$", ".yaml"
    $yamlPath = Join-Path -Path $directory -ChildPath $Yaml

	$commandString = "msiexec /i ""$fileName"" /qn"

    if (Test-Path -LiteralPath $yamlPath) {
        Write-Host "`nFound config file: $Yaml" -ForegroundColor Cyan

		$lines = (Get-Content -LiteralPath $yamlPath -Raw) -split '\r?\n'
		$silentLine = $lines | Where-Object { $_ -match "^\s*Silent:" } | Select-Object -First 1

        if ($silentLine) {
			$installParams = ($silentLine -replace "^\s*Silent:\s*", "").Trim()
			$commandString = "msiexec /i `"$fileName`" $installParams"
			Write-Host "Extracted silent parameters: $installParams" -ForegroundColor Green
		}
    }

    Write-Host "`n--- Command Preview ---" -ForegroundColor Green
    Write-Host $commandString
    Write-Host "`nModify the command below if needed (or just press Enter to accept)"
	write-host 'If modifying, ensure to include: msiexec /i "filename"'
    $userInput = Read-Host -Prompt "> "

    $finalCommand = if (-not [string]::IsNullOrWhiteSpace($userInput)) { $userInput } else { $commandString }

    Write-Host "`nFinal Command: $finalCommand" -ForegroundColor Green
    Write-Host "-----------------------"


	$NewFolder = $networkshare + $ProductInfo.ProductName + "\" + $ProductInfo.ProductVersion + "\"

	if (Test-Path -Path $NewFolder) {
		throw "Version $($ProductInfo.ProductVersion) of $($ProductInfo.ProductName) already exists on your share: $NewFolder"
	}

	New-Item -Path $NewFolder -ItemType Directory -Force | Out-Null

	$ExcludeList = @("__auto_app.ps1", "__Drop Apps Here.lnk")

	if ($script:CopyWholeFolder) {
		# Copy everything in the Auto App folder (except this script and its shortcut), keeping subfolders
		Get-ChildItem -LiteralPath $PSScriptRoot -Force | Where-Object { $ExcludeList -notcontains $_.Name } | Copy-Item -Destination $NewFolder -Recurse -Force
	} else {
		# Copy only this MSI rather than everything next to it
		Copy-Item -LiteralPath $FilePath -Destination $NewFolder -Force
	}

	$RestoreLocation = Get-Location
	Set-Location $Sitecode
	try {
		if ($CreateDeviceCollections -eq "y") {

			$Schedule = New-CMSchedule -DurationInterval Days -DurationCount 0 -RecurInterval Days -RecurCount 7 	#For Device Collection Creation.. Update the membership weekly
			$TestingCollectionsParentPath = 'DeviceCollection'
			$TestingCollectionsFolderName = 'Testing Collections'
			$TestingCollectionsPath = "$TestingCollectionsParentPath\$TestingCollectionsFolderName"

			# Check and create the primary "Testing Collections" folder
			if (-not (Test-Path -Path $TestingCollectionsPath)) {
				Write-Host "Creating primary Device Collection folder: '$TestingCollectionsFolderName'"
				# New-CMFolder requires the parent path and the name of the new folder
				New-CMFolder -ParentFolderPath $TestingCollectionsParentPath -Name $TestingCollectionsFolderName | Out-Null
			}
		}

		# The Automatic Applications folder is normally made by Yoink4CM; create it if Auto App runs first
		if (-not (Test-Path -Path $ApplicationParent)) {
			New-CMFolder -ParentFolderPath 'Application' -Name 'Automatic Applications' | Out-Null
		}

		$FullName = $ProductInfo.ProductName + " " + $ProductInfo.ProductVersion

		$testapp = Get-CMApplication -Name $FullName -ErrorAction SilentlyContinue
		if ($testapp) {
			Write-Host "Application '$FullName' already exists in Configuration Manager, skipping." -ForegroundColor Yellow
			Write-Host "Look for it in: $ApplicationConsolePath (press F5 to refresh if it isn't shown)" -ForegroundColor Cyan
			$script:Outcome = "Already in Configuration Manager"
			return
		}

		$ContentPath = Join-Path $NewFolder $fileName
		New-CMApplication -Name $FullName -SoftwareVersion $ProductInfo.ProductVersion -AutoInstall $True -Description "Automated by Yoink4CM" | Out-Null
		Add-CMMSiDeploymentType -ApplicationName $FullName -DeploymentTypeName $FullName -ContentLocation $ContentPath -Comment "Automated by Yoink4CM" -InstallCommand $finalCommand -EstimatedRuntimeMins 60 -InstallationBehaviorType "InstallForSystem" -LogonRequirementType "WhetherOrNotUserLoggedOn" -MaximumRuntimeMins 120 -force | Out-Null
		$app = Get-CMApplication -Name $FullName
		Move-CMObject -FolderPath $ApplicationParent -InputObject $app
		if ($DistributionPointGroup) { Start-CMContentDistribution -ApplicationName $FullName -DistributionPointGroupName $DistributionPointGroup }
		if ($DeviceCollectionID.Length -eq 8) {
			New-CMApplicationDeployment -ApplicationName $FullName -CollectionID $DeviceCollectionID -DeployAction Install -DeadlineDateTime (get-date) -DeployPurpose Available -UserNotification DisplaySoftwareCenterOnly | Out-Null
		}

		$DCName = $null
		if ($CreateDeviceCollections -eq "y") {

			$DCName = $ProductInfo.ProductName + " < " + $ProductInfo.ProductVersion

			if (Get-CMDeviceCollection -Name $DCName) {
				Write-Host "Device Collection '$DCName' already exists, skipping."
			} else {
				New-CMDeviceCollection -Name $DCName -LimitingCollectionName "All Systems" -RefreshType Periodic -RefreshSchedule $Schedule | Out-Null

				# WQL escapes with backslash
				$wqlName = $ProductInfo.ProductName -replace '\\', '\\' -replace "'", "\'"
				$wqlVersion = $ProductInfo.ProductVersion -replace '\\', '\\' -replace "'", "\'"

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
					$RuleName = "Devices with outdated $($ProductInfo.ProductName) (not $($ProductInfo.ProductVersion), $Bitness)"
					Add-CMDeviceCollectionQueryMembershipRule -CollectionName $DCName -RuleName $RuleName -QueryExpression $Query
				}

				Invoke-CMCollectionUpdate -Name $DCname
				$CollectionToMove = Get-CMDeviceCollection -Name $DCName
				Move-CMObject -InputObject $CollectionToMove -FolderPath $TestingCollectionsPath
			}
		}

		Write-Host "`nCreated Application '$FullName'." -ForegroundColor Green
		Write-Host "Find it in: $ApplicationConsolePath (press F5 to refresh if it isn't shown)" -ForegroundColor Cyan
		if ($DCName) {
			Write-Host "Device collection: Assets and Compliance > Device Collections > Testing Collections > $DCName" -ForegroundColor Cyan
		}
	} finally {
		Set-Location $RestoreLocation
	}
}


$Files = @($FilePath | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) })
if ($Files.Count -eq 0) {
    Write-Host "Error: No valid file detected. Drop one or more .msi files on the shortcut." -ForegroundColor Red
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
	Stop-WithError "Microsoft Configuration Manager console not found. Install the console on this machine and try again."
}
Import-Module (Join-Path $ConsoleBin 'ConfigurationManager.psd1')

# Extra files (transforms, configs) in the Auto App folder belong with the MSI, so the whole folder is copied.
# That only makes sense for a single MSI dropped from the Auto App folder itself.
$script:CopyWholeFolder = $false
if ($Files.Count -eq 1 -and (Split-Path -Parent (Resolve-Path -LiteralPath $Files[0]).Path).TrimEnd('\') -eq $PSScriptRoot.TrimEnd('\')) {
	$script:CopyWholeFolder = $true
} elseif ($Files.Count -gt 1) {
	Write-Host "$($Files.Count) files dropped. Each one becomes its own Application, and only the MSI itself is copied to the share." -ForegroundColor Yellow
} else {
	Write-Host "The MSI is not in the Auto App folder, so only the MSI is copied to the share." -ForegroundColor Yellow
}

$Results = @()
foreach ($File in $Files) {
	Write-Host "`n================ $(Split-Path -Leaf $File) ================" -ForegroundColor Yellow
	$script:Outcome = 'Created'
	try {
		Publish-AutoApp -FilePath $File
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
