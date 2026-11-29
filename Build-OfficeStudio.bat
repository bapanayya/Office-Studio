@echo off
setlocal
echo ========================================================
echo     Office Studio - Android APK & Web Build Script
echo     Spreadsheets, Word Documents & PowerPoint Slides
echo ========================================================
echo.

cd /d "%~dp0"

echo [1/4] Running Core Engine Verification Tests...
call node tests\office-engines.test.js
if %ERRORLEVEL% NEQ 0 (
    echo [ERROR] Verification tests failed! Aborting build.
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo [2/4] Synchronizing Web App & Core Engines to Android Assets...
call node scripts\sync-android.js
if %ERRORLEVEL% NEQ 0 (
    echo [ERROR] Asset synchronization failed!
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo [3/4] Building Android Debug APK with Gradle...
cd android
call gradlew.bat assembleDebug
set BUILD_STATUS=%ERRORLEVEL%
cd ..

if %BUILD_STATUS% NEQ 0 (
    echo [ERROR] Gradle build failed. Check errors above.
    pause
    exit /b %BUILD_STATUS%
)

echo.
echo [4/4] Finalizing Build Artifacts...
set APK_SOURCE=android\app\build\outputs\apk\debug\app-debug.apk

if exist "%APK_SOURCE%" (
    copy "%APK_SOURCE%" "OfficeStudio.apk" /Y
    echo.
    echo ========================================================
    echo   BUILD SUCCESSFUL!
    echo   Standalone APK: %CD%\OfficeStudio.apk
    echo ========================================================
) else (
    echo [WARNING] APK not found at %APK_SOURCE%
)

pause
