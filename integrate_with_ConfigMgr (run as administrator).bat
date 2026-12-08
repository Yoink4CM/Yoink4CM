@echo off
REM This batch file copies the necessary files and folders for Yoink Software.

REM Define source directory (assuming the batch file is in the parent directory of "Yoink4CM" and "Yoink Software.xml")
REM You might need to adjust this if the batch file is in a different location.
set "SOURCE_DIR=%~dp0"

REM Define destination paths
set "DEST_DIR_YOINK_SOFTWARE=C:\Program Files\Yoink Software"
set "DEST_DIR_YOINK_CM=C:\Program Files\Yoink Software\Yoink4CM"

REM Define the two possible console installation paths
set "CM_PATH1=C:\Program Files (x86)\Microsoft Endpoint Manager\AdminConsole"
set "CM_PATH2=C:\Program Files (x86)\Microsoft Configuration Manager\AdminConsole"

REM Check which path exists (Endpoint Manager path wins if both exist)
set "BASE_DIR="
if exist "%CM_PATH2%\" set "BASE_DIR=%CM_PATH2%"
if exist "%CM_PATH1%\" set "BASE_DIR=%CM_PATH1%"
if not defined BASE_DIR goto CONSOLE_NOT_FOUND

REM Define destination variables using the discovered base directory
set "DEST_DIR_XML_1=%BASE_DIR%\XmlStorage\Extensions\Actions\3ad39fd0-efd6-11d0-bdcf-00a0c909fdd7"
set "DEST_DIR_XML_2=%BASE_DIR%\XmlStorage\Extensions\Actions\d2e2cba7-98f5-4d3b-bc2f-b670f0621207"
REM Right-click menu on device collections
set "DEST_DIR_XML_3=%BASE_DIR%\XmlStorage\Extensions\Actions\a92615d6-9df3-49ba-a8c9-6ecb0e8b956b"

echo Target 1: "%DEST_DIR_XML_1%"
echo Target 2: "%DEST_DIR_XML_2%"
echo Target 3: "%DEST_DIR_XML_3%"
echo.
echo --- Starting Yoink Software File Copy Operations ---
echo.

REM 1. Copy the subfolder "Yoink4CM" to "C:\Program Files\Yoink Software\Yoink4CM"
echo Creating destination directory if it doesn't exist: "%DEST_DIR_YOINK_CM%"
md "%DEST_DIR_YOINK_CM%" 2>nul
echo Copying "Yoink4CM" folder...
xcopy "%SOURCE_DIR%Yoink4CM" "%DEST_DIR_YOINK_CM%\" /E /I /H /K /Y
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to copy Yoink4CM folder.
) else (
    echo Yoink4CM folder copied successfully.
)
echo.

REM Copy config.ps1 to the correct location
echo Creating destination directory if it doesn't exist: "%DEST_DIR_YOINK_SOFTWARE%"
md "%DEST_DIR_YOINK_SOFTWARE%" 2>nul
echo Copying "config.ps1" to "%DEST_DIR_YOINK_SOFTWARE%"...
copy "%SOURCE_DIR%config.ps1" "%DEST_DIR_YOINK_SOFTWARE%\" /Y
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to copy config.ps1. Please ensure config.ps1 exists in the source directory.
) else (
    echo config.ps1 copied successfully to "%DEST_DIR_YOINK_SOFTWARE%".
)
echo.

REM Define the path to config.ps1
set "CONFIG_PS1_PATH=%DEST_DIR_YOINK_SOFTWARE%\config.ps1"

cls

REM Ask for Site Code and append to config.ps1
REM select_site_code.ps1 lists the site codes this machine already knows about (console connections,
REM site server, client), lets the user pick one or type another, and saves the choice to a temp file.
REM If it can't run, fall back to typing the code.
set "SITE_CODE="
if not exist "%SOURCE_DIR%select_site_code.ps1" goto GET_SITE_CODE
set "SITE_CODE_FILE=%TEMP%\yoink_site_code.txt"
del "%SITE_CODE_FILE%" 2>nul
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SOURCE_DIR%select_site_code.ps1" -ConsolePath "%BASE_DIR%" -OutFile "%SITE_CODE_FILE%"
if %ERRORLEVEL% NEQ 0 goto SITE_CODE_FALLBACK
if exist "%SITE_CODE_FILE%" set /p SITE_CODE=<"%SITE_CODE_FILE%"
del "%SITE_CODE_FILE%" 2>nul
if defined SITE_CODE goto SITE_CODE_CHOSEN

:SITE_CODE_FALLBACK
echo.
echo The site code list could not be used. Please type the site code instead.
echo.

:GET_SITE_CODE
set "SITE_CODE="
set /p "SITE_CODE=Enter the 3-character Site Code (e.g., ABC): "

REM Validate that the input is exactly 3 characters
if not defined SITE_CODE (
    echo ERROR: Site Code cannot be empty.
    goto GET_SITE_CODE
)
if "%SITE_CODE:~3,1%"=="" (
    REM Check if the length is exactly 3
    if not "%SITE_CODE:~2,1%"=="" (
        echo Site Code entered: %SITE_CODE%
    ) else (
        echo ERROR: Site Code must be exactly 3 characters.
        goto GET_SITE_CODE
    )
) else (
    echo ERROR: Site Code must be exactly 3 characters.
    goto GET_SITE_CODE
)

:SITE_CODE_CHOSEN
REM Append a colon to the site code
set "SITE_CODE=%SITE_CODE%:"
echo Final Site Code with colon: %SITE_CODE%
echo.

REM Append the $SiteCode variable to config.ps1
echo Appending Site Code to "%CONFIG_PS1_PATH%"...
echo $SiteCode = "%SITE_CODE%" >> "%CONFIG_PS1_PATH%"
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to append Site Code to config.ps1.
) else (
    echo Site Code appended successfully to config.ps1.
)
echo.

cls

REM --- Ask for Network Share Name and append to config.ps1 ---
:GET_NETWORK_SHARE
set "NETWORK_SHARE="

set /p "NETWORK_SHARE=Enter your network share name where applications and packages will be stored (e.g., \\Server\Share): "

if not defined NETWORK_SHARE (
    echo ERROR: Network Share Name cannot be empty.
    goto GET_NETWORK_SHARE
)

REM Check if the network share name ends with a backslash and remove it
if "%NETWORK_SHARE:~-1%"=="\" (
    set "NETWORK_SHARE=%NETWORK_SHARE:~0,-1%"
    echo Removed trailing backslash from Network Share Name.
)

REM Add "\Auto Update" subfolder to the network share name
set "NETWORK_SHARE=%NETWORK_SHARE%\Auto Update\"

echo Network Share Name (with Auto Update) entered: %NETWORK_SHARE%
echo.

REM Append the $NetworkShare variable to config.ps1
echo Appending Network Share Name to "%CONFIG_PS1_PATH%"...
echo $NetworkShare = "%NETWORK_SHARE%" >> "%CONFIG_PS1_PATH%"
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to append Network Share Name to config.ps1.
) else (
    echo Network Share Name appended successfully to config.ps1.
)
echo.

cls

REM --- Ask for Device Collection ID and append to config.ps1 ---
:GET_DEVICE_COLLECTION_ID
set "DEVICE_COLLECTION_ID="
echo Enter the Device Collection ID for test deployments (e.g., ABC00001).
echo Press 1 and then enter if you do not wish to automatically deploy to a test collection (can be changed later).
set /p "DEVICE_COLLECTION_ID=Enter the Device Collection ID: "

if not defined DEVICE_COLLECTION_ID (
    echo ERROR: Device Collection ID cannot be empty.
    goto GET_DEVICE_COLLECTION_ID
)
echo Device Collection ID entered: %DEVICE_COLLECTION_ID%
echo.

REM Append the $DeviceCollectionID variable to config.ps1
echo Appending Device Collection ID to "%CONFIG_PS1_PATH%"...
echo $DeviceCollectionID = "%DEVICE_COLLECTION_ID%" >> "%CONFIG_PS1_PATH%"
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to append Device Collection ID to config.ps1.
) else (
    echo Device Collection ID appended successfully to config.ps1.
)
echo.

cls

REM --- Ask for Distribution Point Group Name and append to config.ps1 ---
REM select_dp_group.ps1 lists the groups from Configuration Manager, lets the user pick one by number,
REM and writes the choice to config.ps1. If it can't run, fall back to typing the name.
if not exist "%SOURCE_DIR%select_dp_group.ps1" goto GET_DP_GROUP_NAME
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SOURCE_DIR%select_dp_group.ps1" -SiteCode "%SITE_CODE%" -ConsolePath "%BASE_DIR%" -ConfigPath "%CONFIG_PS1_PATH%"
if %ERRORLEVEL% EQU 0 goto DP_GROUP_DONE
echo.
echo The Distribution Point Group list could not be used. Please type the name instead.
echo.

:GET_DP_GROUP_NAME
set "DP_GROUP_NAME="
set /p "DP_GROUP_NAME=Enter the Distribution Point Group Name new packages and applications should be distributed to (e.g., Paris Office): "

if not defined DP_GROUP_NAME (
    echo ERROR: Distribution Point Group Name cannot be empty.
    goto GET_DP_GROUP_NAME
)
echo Distribution Point Group Name entered: %DP_GROUP_NAME%
echo.

REM Append the $DPGroupName variable to config.ps1
echo Appending Distribution Point Group Name to "%CONFIG_PS1_PATH%"...
REM Clear the error level left by the picker so the check below only reflects the append
ver > nul
echo $DistributionPointGroup = "%DP_GROUP_NAME%" >> "%CONFIG_PS1_PATH%"
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to append Distribution Point Group Name to config.ps1.
) else (
    echo Distribution Point Group Name appended successfully to config.ps1.
)

:DP_GROUP_DONE
echo.
pause

cls


REM --- Ask for Device Collection Creation and append to config.ps1 ---

:GET_CREATE_DEVICE_COLLECTIONS
set "CreateDeviceCollections="
set /p "CreateDeviceCollections=Create a new Device Collection for each application/package downloaded? (y/n): "

REM Validate that the input is 'y' or 'n' (case-insensitive)
if /i not "%CreateDeviceCollections%"=="y" if /i not "%CreateDeviceCollections%"=="n" (
    echo ERROR: Invalid input. Please enter 'y' for Yes or 'n' for No.
    goto GET_CREATE_DEVICE_COLLECTIONS
)

REM Standardize to lowercase 'y' or 'n' for the variable
if /i "%CreateDeviceCollections%"=="Y" set "CreateDeviceCollections=y"
if /i "%CreateDeviceCollections%"=="N" set "CreateDeviceCollections=n"

echo Create Device Collections setting entered: %CreateDeviceCollections%
echo.

REM Append the $CreateDeviceCollections variable to config.ps1
echo Appending Create Device Collections setting to "%CONFIG_PS1_PATH%"...
echo $CreateDeviceCollections = "%CreateDeviceCollections%" >> "%CONFIG_PS1_PATH%"
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to append Create Device Collections setting to config.ps1.
) else (
    echo Create Device Collections setting appended successfully to config.ps1.
)
echo.

cls

REM --- Ask how old Yoink4CM applications and packages must be before the cleanup offers to remove them ---
:GET_CLEANUP_DAYS
set "CLEANUP_DAYS="
set /p "CLEANUP_DAYS=How many days old should applications and packages be before the cleanup offers to remove them? (press Enter for 120): "
if not defined CLEANUP_DAYS set "CLEANUP_DAYS=120"
echo %CLEANUP_DAYS%| findstr /r /x "[1-9][0-9]*" >nul
if errorlevel 1 (
    echo ERROR: Please enter a whole number of days, for example 120.
    goto GET_CLEANUP_DAYS
)
echo Cleanup age entered: %CLEANUP_DAYS% days
echo.

echo Appending cleanup age to "%CONFIG_PS1_PATH%"...
echo $CleanupAgeDays = %CLEANUP_DAYS% >> "%CONFIG_PS1_PATH%"
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to append cleanup age to config.ps1.
) else (
    echo Cleanup age appended successfully to config.ps1.
)
echo.
REM --------------------------------------------------------------------------

REM 2. Copy the right-click menus into the console. The cleanup age is written into the menu text.
call :COPY_MENU "%SOURCE_DIR%Yoink Software.xml" "%DEST_DIR_XML_1%"
call :COPY_MENU "%SOURCE_DIR%Yoink Software.xml" "%DEST_DIR_XML_2%"
call :COPY_MENU "%SOURCE_DIR%Yoink Collections.xml" "%DEST_DIR_XML_3%"
echo -------------------------------------
echo --- All copy operations complete. ---
echo -------------------------------------
echo.
echo.
echo Add your applications to: C:\Program Files\Yoink Software\Yoink4CM\monthly.ps1
echo C:\Program Files\Yoink Software\Yoink4CM\quarterly.ps1
echo.
echo Your server settings have been saved to C:\Program Files\Yoink Software\config.ps1
echo.
set /p userAnswer="Do you wish to open the documentation in your browser? (y/n): "
if /i "%userAnswer%"=="y" goto OPENDOC
if /i "%userAnswer%"=="Y" goto OPENDOC

goto CONTINUE

:OPENDOC
echo Opening documentation in your browser...
rundll32 url.dll,FileProtocolHandler https://github.com/yoink4cm/yoink4cm

:CONTINUE

echo.
echo Please relaunch Microsoft Configuration Manager Console to finish integration.
echo Yoink Software integration can be found in the context menus under Application Management --^> Applications, and Application Management --^> Packages.
echo Right-click a device collection for Yoink Software --^> Add devices from a list.
echo.
echo Questions?  https://github.com/yoink4cm/yoink4cm

pause
exit /b 0

REM Copies a menu file (%1) into a console menu folder (%2), writing the cleanup age into the menu text.
REM Falls back to a plain copy if PowerShell can't do it.
:COPY_MENU
echo Copying "%~nx1" to "%~2"...
md "%~2" 2>nul
set "MENU_SRC=%~1"
set "MENU_DEST=%~2\%~nx1"
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$t = [IO.File]::ReadAllText($env:MENU_SRC); $t = $t.Replace('> 120 days ago', '> ' + $env:CLEANUP_DAYS + ' days ago'); [IO.File]::WriteAllText($env:MENU_DEST, $t)"
if %ERRORLEVEL% EQU 0 (
    echo Copied successfully.
    echo.
    exit /b 0
)
copy "%~1" "%~2\" /Y
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to copy "%~nx1" to "%~2".
) else (
    echo Copied successfully.
)
echo.
exit /b 0

:CONSOLE_NOT_FOUND
echo ERROR: Microsoft Configuration Manager console not found in expected locations.
echo Install the Configuration Manager console on this machine and run this file again.
pause
exit /b 1
