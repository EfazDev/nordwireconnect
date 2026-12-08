Unicode True
!include "LogicLib.nsh"
!include "x64.nsh"
!include "FileFunc.nsh"
!insertmacro GetSize

!ifndef APP_VERSION
  !define APP_VERSION "1.5.0u"
!endif

Name "NordWireConnect"
Caption "NordWireConnect v${APP_VERSION} Installer"
OutFile "..\dist\NordWireConnectInstaller.exe"
InstallDir "$PROGRAMFILES64\NordWireConnect"
RequestExecutionLevel admin
Icon "..\Resources\app_icon.ico"
SetCompressor /SOLID lzma
ShowInstDetails show
AutoCloseWindow true

VIProductVersion "1.5.0.0"
VIAddVersionKey "ProductName" "NordWireConnectInstaller"
VIAddVersionKey "CompanyName" "EfazDev"
VIAddVersionKey "FileDescription" "NordWireConnect Installer"
VIAddVersionKey "FileVersion" "1.5.0.0"
VIAddVersionKey "ProductVersion" "1.5.0.0"
VIAddVersionKey "LegalCopyright" "Copyright (C) EfazDev"

Page instfiles

Section "Install"
    SetRegView 64
    ${If} ${RunningX64}
        ${DisableX64FSRedirection}
    ${EndIf}

    DetailPrint "Stopping NordWireConnect service and processes..."
    nsExec::Exec '"$SYSDIR\sc.exe" stop NordWireConnectService'
    Pop $0
    nsExec::Exec '"$SYSDIR\taskkill.exe" /IM NordWireConnectService.exe /F'
    Pop $0
    nsExec::Exec '"$SYSDIR\taskkill.exe" /IM NordWireConnect.exe /F'
    Pop $0
    Sleep 3000

    IfFileExists "$INSTDIR\*.*" 0 install_copy
    DetailPrint "Cleaning previous installation files..."
    FindFirst $R0 $R1 "$INSTDIR\*.*"
clean_loop:
    StrCmp $R1 "" clean_done
    StrCmp $R1 "." clean_next
    StrCmp $R1 ".." clean_next
    StrCmp $R1 "Logs" clean_next
    StrCmp $R1 "Data" clean_next
    IfFileExists "$INSTDIR\$R1\*.*" 0 clean_file
    RMDir /r "$INSTDIR\$R1"
    Goto clean_next
clean_file:
    Delete "$INSTDIR\$R1"
clean_next:
    FindNext $R0 $R1
    Goto clean_loop
clean_done:
    FindClose $R0

install_copy:
    DetailPrint "Copying NordWireConnect files..."
    SetOutPath "$INSTDIR"
    File /r "..\build\NordWireConnect\*.*"
    SetOutPath "$INSTDIR\Resources"
    File /r "..\Resources\*.*"

    DetailPrint "Creating NordWireConnect Service..."
    nsExec::Exec '"$SYSDIR\sc.exe" delete NordWireConnectService'
    Pop $0
    Sleep 500
    nsExec::Exec '"$SYSDIR\sc.exe" create NordWireConnectService binPath= "\"$INSTDIR\NordWireConnect.exe\" --service" start= auto'
    Pop $0
    StrCmp $0 "0" svc_created
    Sleep 1500
    nsExec::Exec '"$SYSDIR\sc.exe" create NordWireConnectService binPath= "\"$INSTDIR\NordWireConnect.exe\" --service" start= auto'
    Pop $0
    StrCmp $0 "0" svc_created
    MessageBox MB_OK|MB_ICONSTOP "Failed to create NordWireConnectService (exit code: $0)."
    Abort

svc_created:
    DetailPrint "Starting NordWireConnect Service..."
    nsExec::Exec '"$SYSDIR\sc.exe" start NordWireConnectService'
    Pop $0

    DetailPrint "Registering NordWireConnect..."
    WriteRegStr HKLM "Software\NordWireConnect" "InstallPath" "$INSTDIR"
    WriteRegDWORD HKLM "Software\NordWireConnect" "Installed" 1

    ${GetSize} "$INSTDIR" "/S=0K" $0 $1 $2
    WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect" "UninstallString" '"$INSTDIR\NordWireConnect.exe" -uninstall-nord-wire-connect'
    WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect" "DisplayName" "NordWireConnect"
    WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect" "DisplayVersion" "${APP_VERSION}"
    WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect" "DisplayIcon" "$INSTDIR\Resources\app_icon.ico"
    WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect" "InstallLocation" "$INSTDIR"
    WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect" "Publisher" "EfazDev"
    WriteRegDWORD HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect" "EstimatedSize" $0

    DetailPrint "NordWireConnect installation complete!"
    Sleep 1500
SectionEnd
