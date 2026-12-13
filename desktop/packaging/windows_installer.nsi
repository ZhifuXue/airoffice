; ==========================================================================
; AirOffice (轻氧办公) — Authentic Windows x64 NSIS GUI Setup Script
; ==========================================================================
Unicode True
!include "MUI2.nsh"

Name "AirOffice (轻氧办公)"
OutFile "${OUT_FILE}"
InstallDir "$PROGRAMFILES64\AirOffice"
InstallDirRegKey HKCU "Software\AirOffice" ""
RequestExecutionLevel admin

!define MUI_ABORTWARNING
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "SimpChinese"
!insertmacro MUI_LANGUAGE "English"

Section "AirOffice Core" SecCore
  SetOutPath "$INSTDIR"
  File "${BIN_FILE}"
  File "${README_FILE}"

  WriteRegStr HKCU "Software\AirOffice" "" $INSTDIR
  WriteUninstaller "$INSTDIR\Uninstall.exe"

  CreateDirectory "$SMPROGRAMS\AirOffice"
  CreateShortcut "$SMPROGRAMS\AirOffice\AirOffice (轻氧办公).lnk" "$INSTDIR\AirOffice.exe"
  CreateShortcut "$SMPROGRAMS\AirOffice\Uninstall.lnk" "$INSTDIR\Uninstall.exe"
  CreateShortcut "$DESKTOP\AirOffice (轻氧办公).lnk" "$INSTDIR\AirOffice.exe"

  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "DisplayName" "AirOffice (轻氧办公) 1.1.0"
  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "Publisher" "AirOffice Open Craft"
  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "DisplayVersion" "1.1.0"
SectionEnd

Section "Uninstall"
  Delete "$INSTDIR\AirOffice.exe"
  Delete "$INSTDIR\README.md"
  Delete "$INSTDIR\Uninstall.exe"
  Delete "$DESKTOP\AirOffice (轻氧办公).lnk"
  Delete "$SMPROGRAMS\AirOffice\AirOffice (轻氧办公).lnk"
  Delete "$SMPROGRAMS\AirOffice\Uninstall.lnk"
  RMDir "$SMPROGRAMS\AirOffice"
  RMDir "$INSTDIR"
  DeleteRegKey HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice"
  DeleteRegKey HKCU "Software\AirOffice"
SectionEnd
