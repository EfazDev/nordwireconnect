@echo off
setlocal

rem Build & Sign NordWireConnect (Nuitka Standalone)
if exist build rmdir /s /q build
python -m nuitka ^
    --standalone ^
    --assume-yes-for-downloads ^
    --remove-output ^
    --enable-plugin=tk-inter ^
    --nofollow-import-to=unittest,test,pydoc,doctest,setuptools,pip,distutils ^
    --msvc=latest ^
    --jobs=2 ^
    --low-memory ^
    --python-flag=no_docstrings ^
    --nofollow-import-to=PIL,pystray ^
    --windows-console-mode=attach ^
    --windows-icon-from-ico="Resources/app_icon.ico" ^
    --include-package=Modules ^
    --include-module=win32timezone ^
    --include-module=win32cred ^
    --include-module=servicemanager ^
    --include-module=win32serviceutil ^
    --include-package=truststore ^
    --company-name="EfazDev" ^
    --product-name="NordWireConnect" ^
    --file-version="1.5.0.0" ^
    --product-version="1.5.0.0" ^
    --output-dir="build" ^
    --output-filename="NordWireConnect.exe" ^
    NordWireConnect.py
if errorlevel 1 exit /b %errorlevel%

move "build\NordWireConnect.dist" "build\NordWireConnect"
call :sign_file "build\NordWireConnect\NordWireConnect.exe"
if errorlevel 1 exit /b %errorlevel%
if not exist dist mkdir dist

rem Build & Sign NordWireConnectInstaller (NSIS)
set "MAKENSIS="
for /f "delims=" %%I in ('where makensis 2^>nul') do if not defined MAKENSIS set "MAKENSIS=%%I"
if not defined MAKENSIS if exist "%ProgramFiles(x86)%\NSIS\makensis.exe" set "MAKENSIS=%ProgramFiles(x86)%\NSIS\makensis.exe"
if not defined MAKENSIS if exist "%ProgramFiles%\NSIS\makensis.exe" set "MAKENSIS=%ProgramFiles%\NSIS\makensis.exe"
if not defined MAKENSIS (
    echo Error: makensis.exe ^(NSIS^) was not found.
    exit /b 1
)
"%MAKENSIS%" /V2 /DAPP_VERSION="1.5.0u" Installer\Installer.nsi
set "NSIS_ERR=%errorlevel%"

rem Build NordWireConnectInstaller (WiX MSI)
set "MSI_ERR=0"
if not defined SKIP_MSI (
    set "WIX="
    for /f "delims=" %%I in ('where wix 2^>nul') do if not defined WIX set "WIX=%%I"
    if not defined WIX if exist "%USERPROFILE%\.dotnet\tools\wix.exe" set "WIX=%USERPROFILE%\.dotnet\tools\wix.exe"
    if defined WIX (
        "%WIX%" build -arch x64 -d ProductVersion=1.5.0.0 -b AppDir="%CD%\build\NordWireConnect" -b ResDir="%CD%\Resources" -o "dist\NordWireConnectInstaller.msi" Installer\Installer.wxs
        set "MSI_ERR=%errorlevel%"
    ) else if defined REQUIRE_MSI (
        echo Error: wix.exe was not found.
        set "MSI_ERR=1"
    ) else (
        echo Note: wix not found; skipping MSI build ^(install with: dotnet tool install --global wix --version 5.*^).
    )
)

rmdir /s /q build
if not "%NSIS_ERR%"=="0" exit /b %NSIS_ERR%
if not "%MSI_ERR%"=="0" exit /b %MSI_ERR%
call :sign_file "dist\NordWireConnectInstaller.exe"
if errorlevel 1 exit /b %errorlevel%
if exist "dist\NordWireConnectInstaller.msi" (
    call :sign_file "dist\NordWireConnectInstaller.msi"
    if errorlevel 1 exit /b %errorlevel%
)
exit /b 0

:sign_file
if defined SKIP_SIGN exit /b 0
if defined SIGN_PFX_PATH (
    set "SIGN_TARGET=%~1"
    powershell -NoProfile -Command "$a = @('sign','/f',$env:SIGN_PFX_PATH); if ($env:SIGN_PFX_PASS) { $a += @('/p',$env:SIGN_PFX_PASS) }; $a += @('/fd','SHA256','/d','NordWireConnect','/du','https://www.efaz.dev','/tr','http://timestamp.digicert.com','/td','SHA256',$env:SIGN_TARGET); & signtool @a; exit $LASTEXITCODE"
    exit /b %errorlevel%
)
signtool sign /a /fd SHA256 /d "NordWireConnect" /du "https://www.efaz.dev" /tr http://timestamp.digicert.com /td SHA256 "%~1"
exit /b %errorlevel%
