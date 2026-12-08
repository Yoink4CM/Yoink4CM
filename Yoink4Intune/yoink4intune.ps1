## Define variables here

#Do Not Change 
$Pattern = "Silent:"											#used extract silent install command from msi or exe yaml
$CMPSSuppressFastNotUsedCheck = $true							#Likely doesn't need to be changed.. suppress messages from Config Manager cmdlets.. cleaner execution screen, doesn't affect outcome
$url = "https://github.com/Microsoft/Microsoft-Win32-Content-Prep-Tool"


## Determine month so we can download monthly, quarterly updates

$Month = (Get-Date -UFormat "%m")





# Get the script's directory for reliable pathing
$scriptDirectory = $PSScriptRoot

# Check and create "Downloads" subfolder
$TempFolder = Join-Path -Path $scriptDirectory -ChildPath "Downloads"
if (-not (Test-Path -Path $TempFolder)) {
    Write-Host "Creating 'Downloads' folder at: $TempFolder"
    New-Item -Path $TempFolder -ItemType Directory | Out-Null
} else {
	Remove-Item -Path $TempFolder\* -Recurse -Force
}

# Check and create "Packaged" subfolder
$packagedFolder = Join-Path -Path $scriptDirectory -ChildPath "Packaged"
if (-not (Test-Path -Path $packagedFolder)) {
    Write-Host "Creating 'Packaged' folder at: $packagedFolder"
    New-Item -Path $packagedFolder -ItemType Directory | Out-Null
} else {
    
}

# Check and create "Prep Tool" subfolder
$ToolFolder = Join-Path -Path $scriptDirectory -ChildPath "Prep Tool"
$ToolExe = Join-Path -Path $ToolFolder -ChildPath "IntuneWinAppUtil.exe"
if (-not (Test-Path -Path $ToolFolder)) {
	Write-Host ""
    Write-Host "Creating 'Prep Tool' folder at: $ToolFolder"
    New-Item -Path $ToolFolder -ItemType Directory | Out-Null
}

# Nothing can be packaged without the Prep Tool, so stop here until it's in place
if (-not (Test-Path -Path $ToolExe)) {
	Write-Host "You must download the Microsoft Win32 Content Prep Tool from: $url"
	Write-Host "Please copy the extracted contents (including IntuneWinAppUtil.exe) to: $ToolFolder"
	$response = Read-Host "Open the web page for the Microsoft Win32 Content Prep Tool? (y/n)"

	# Check the user's response (case-insensitive)
	if ($response -match "^y(es)?$") {
		Write-Host "Opening $url"
		Start-Process $url
	}
	exit
}

## Download Monthly Updates


. (Join-Path -Path $scriptDirectory -ChildPath "monthly.ps1")


## Download Quarterly Updates

if ($Month -eq '01' -or $Month -eq '04' -or $Month -eq '07' -or $Month -eq '10') {

    . (Join-Path -Path $scriptDirectory -ChildPath "quarterly.ps1")

}



cd $TempFolder


$files = Get-ChildItem *.yaml -Path '.'

foreach ($file in $files) {
    # Get the base name without the extension
    $Filename2 = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)

    Write-Host "Processing $($file.Name)..."
    $Newfolder = Join-Path -Path $TempFolder -ChildPath $Filename2

    # Create new folder
    New-Item -ItemType Directory -Force -Path $Newfolder

    # Copy the specific .yaml file
    Copy-Item -Path $file.FullName -Destination $Newfolder
	
	
	# Reset for each file, so a file without a Silent: line doesn't get the previous file's arguments
	$SilentArgument = ""
	Select-String -Path $file.FullName -Pattern $Pattern | Select-Object -First 1 | ForEach {
    		$VarIndex = $_.Line.IndexOf($Pattern)
    		$SilentArgument = ($_.Line.Substring($VarIndex,($_.Line.Length - $VarIndex)) -replace "^$Pattern").Trim()
	}
	if (-not $SilentArgument) {
		Write-Host "  No Silent: line found in $($file.Name); the install command will have no switches." -ForegroundColor Yellow
	}
	$silentArgumentFilePath = Join-Path -Path $packagedFolder -ChildPath "$Filename2.txt"
    Write-Host "  Creating silent argument file: $silentArgumentFilePath"
	$FinalArgument = "$Filename2 $SilentArgument"
    Set-Content -Path $silentArgumentFilePath -Value $FinalArgument

    # Define paths for both .exe and .msi files
    $exePath = Join-Path -Path $file.DirectoryName -ChildPath "$Filename2.exe"
    $msiPath = Join-Path -Path $file.DirectoryName -ChildPath "$Filename2.msi"

    # Check for the .exe file first
    if (Test-Path -Path $exePath) {
        Write-Host "Found corresponding .exe file: $exePath"
        Copy-Item -Path $exePath -Destination $Newfolder
		# The setup file must be the copy inside the source folder (-c)
		& $ToolExe -c "$Newfolder" -s (Join-Path -Path $Newfolder -ChildPath "$Filename2.exe") -o "$packagedFolder" -q
    } 
    # If the .exe file is not found, check for the .msi file
    elseif (Test-Path -Path $msiPath) {
        Write-Host "Found corresponding .msi file: $msiPath"
        Copy-Item -Path $msiPath -Destination $Newfolder
		& $ToolExe -c "$Newfolder" -s (Join-Path -Path $Newfolder -ChildPath "$Filename2.msi") -o "$packagedFolder" -q
    } 
    # If neither file is found
    else {
        Write-Host "  No corresponding .exe or .msi file found for $Filename2.yaml, skipping."
    }
}
