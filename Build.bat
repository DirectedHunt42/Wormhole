@echo off
setlocal

set "SCRIPT_DIR=%~dp0"
set "DOWNLOADS_DIR=%USERPROFILE%\Downloads"
set "STAGE_DIR="
set "ISCC="

echo.
echo ========================================
echo         Wormhole installer build
echo ========================================
echo.
echo [1/5] Checking build tools and app files...

if not exist "%SCRIPT_DIR%Compile.bat" goto :missing_source
if not exist "%SCRIPT_DIR%wormhole.py" goto :missing_source
if not exist "%SCRIPT_DIR%Requirements.txt" goto :missing_source
if not exist "%SCRIPT_DIR%LICENSE.txt" goto :missing_source
if not exist "%SCRIPT_DIR%Extras\Wormhole_Setup.iss" goto :missing_source
if not exist "%SCRIPT_DIR%Icons\Installer Icon.ico" goto :missing_source
if not exist "%SCRIPT_DIR%Icons\Wormhole_Icon.ico" goto :missing_source
if not exist "%SCRIPT_DIR%Icons\Wormhole_Icon.png" goto :missing_source
if not exist "%SCRIPT_DIR%Fonts\*.ttf" goto :missing_source

set "ISCC_X86_7=%ProgramFiles(x86)%\Inno Setup 7\ISCC.exe"
set "ISCC_X64_7=%ProgramFiles%\Inno Setup 7\ISCC.exe"
set "ISCC_X86_6=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
set "ISCC_X64_6=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist "%ISCC_X86_7%" set "ISCC=%ISCC_X86_7%"
if not defined ISCC if exist "%ISCC_X64_7%" set "ISCC=%ISCC_X64_7%"
if not defined ISCC if exist "%ISCC_X86_6%" set "ISCC=%ISCC_X86_6%"
if not defined ISCC if exist "%ISCC_X64_6%" set "ISCC=%ISCC_X64_6%"
if not defined ISCC call :find_inno_registry "HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 7_is1"
if not defined ISCC call :find_inno_registry "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 7_is1"
if not defined ISCC call :find_inno_registry "HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 7_is1"
if not defined ISCC call :find_inno_registry "HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1"
if not defined ISCC call :find_inno_registry "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1"
if not defined ISCC call :find_inno_registry "HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1"
if not defined ISCC for /f "delims=" %%I in ('where.exe ISCC.exe 2^>nul') do if not defined ISCC set "ISCC=%%I"
if not defined ISCC goto :missing_inno

if not exist "%DOWNLOADS_DIR%\" mkdir "%DOWNLOADS_DIR%"
if not exist "%DOWNLOADS_DIR%\" goto :downloads_error

echo Inno Setup compiler: "%ISCC%"
echo Installer destination: "%DOWNLOADS_DIR%\Wormhole_setup.exe"
echo.
echo [2/5] Compiling Wormhole application...
set "WORMHOLE_NO_PAUSE=1"
call "%SCRIPT_DIR%Compile.bat"
set "COMPILE_EXIT=%ERRORLEVEL%"
set "WORMHOLE_NO_PAUSE="
if not "%COMPILE_EXIT%"=="0" goto :compile_error
if not exist "%SCRIPT_DIR%wormhole.exe" goto :missing_exe

echo.
echo [3/5] Staging only the files required by the installer...
:choose_stage
set "STAGE_DIR=%DOWNLOADS_DIR%\Wormhole_Installer_Stage_%RANDOM%_%RANDOM%"
if exist "%STAGE_DIR%\" goto :choose_stage
mkdir "%STAGE_DIR%\Extras" "%STAGE_DIR%\Icons" "%STAGE_DIR%\Fonts"
if errorlevel 1 goto :stage_error

copy /Y "%SCRIPT_DIR%wormhole.exe" "%STAGE_DIR%\wormhole.exe" >nul
if errorlevel 1 goto :stage_error
copy /Y "%SCRIPT_DIR%LICENSE.txt" "%STAGE_DIR%\LICENSE.txt" >nul
if errorlevel 1 goto :stage_error
copy /Y "%SCRIPT_DIR%Icons\Wormhole_Icon.ico" "%STAGE_DIR%\Icons\Wormhole_Icon.ico" >nul
if errorlevel 1 goto :stage_error
copy /Y "%SCRIPT_DIR%Icons\Wormhole_Icon.png" "%STAGE_DIR%\Icons\Wormhole_Icon.png" >nul
if errorlevel 1 goto :stage_error
copy /Y "%SCRIPT_DIR%Icons\Installer Icon.ico" "%STAGE_DIR%\Icons\Installer Icon.ico" >nul
if errorlevel 1 goto :stage_error
copy /Y "%SCRIPT_DIR%Extras\Wormhole_Setup.iss" "%STAGE_DIR%\Extras\Wormhole_Setup.iss" >nul
if errorlevel 1 goto :stage_error
xcopy /Y /I /Q "%SCRIPT_DIR%Fonts\*.ttf" "%STAGE_DIR%\Fonts" >nul
if errorlevel 1 goto :stage_error

echo Staged executable, license, icons, fonts, and setup script.
echo.
echo [4/5] Building the Windows installer...
pushd "%STAGE_DIR%\Extras"
if errorlevel 1 goto :stage_error
"%ISCC%" "Wormhole_Setup.iss"
set "ISCC_EXIT=%ERRORLEVEL%"
popd
if not "%ISCC_EXIT%"=="0" goto :inno_error
if not exist "%STAGE_DIR%\Wormhole_setup.exe" goto :installer_missing

echo.
echo [5/5] Publishing installer and cleaning the staging directory...
move /Y "%STAGE_DIR%\Wormhole_setup.exe" "%DOWNLOADS_DIR%\Wormhole_setup.exe" >nul
if errorlevel 1 goto :publish_error
if not exist "%DOWNLOADS_DIR%\Wormhole_setup.exe" goto :publish_error
rmdir /S /Q "%STAGE_DIR%"
if exist "%STAGE_DIR%\" echo WARNING: Could not remove temporary files at "%STAGE_DIR%".

echo.
echo Build complete: "%DOWNLOADS_DIR%\Wormhole_setup.exe"
goto :success

:missing_source
echo ERROR: A required Wormhole source file or asset is missing.
goto :failure

:missing_inno
echo ERROR: Inno Setup 6 or 7 was not found. Install it or add ISCC.exe to PATH.
goto :failure

:downloads_error
echo ERROR: Could not create the Downloads folder "%DOWNLOADS_DIR%".
goto :failure

:compile_error
echo ERROR: Compile.bat failed with exit code %COMPILE_EXIT%.
goto :failure

:missing_exe
echo ERROR: Compile.bat completed but "%SCRIPT_DIR%wormhole.exe" was not created.
goto :failure

:stage_error
echo ERROR: Failed while staging the installer files.
goto :failure

:inno_error
echo ERROR: Inno Setup failed with exit code %ISCC_EXIT%.
goto :failure

:installer_missing
echo ERROR: Inno Setup reported success but did not create Wormhole_setup.exe.
goto :failure

:publish_error
echo ERROR: The installer could not be moved to Downloads.
echo The completed installer, if present, is retained in "%STAGE_DIR%".
goto :failure_keep_stage

:failure
if defined STAGE_DIR if exist "%STAGE_DIR%\" rmdir /S /Q "%STAGE_DIR%"
:failure_keep_stage
echo.
echo Build failed. Review the messages above.
if /I not "%~1"=="--no-pause" pause
exit /B 1

:success
if /I not "%~1"=="--no-pause" pause
exit /B 0

:find_inno_registry
set "INNO_UNINSTALL="
for /f "tokens=2,*" %%A in ('reg query "%~1" /v UninstallString 2^>nul') do set "INNO_UNINSTALL=%%B"
if defined INNO_UNINSTALL for %%I in (%INNO_UNINSTALL%) do if not defined ISCC if exist "%%~dpIISCC.exe" set "ISCC=%%~dpIISCC.exe"
exit /B 0
