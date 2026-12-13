; ==========================================================================
; Plume Studio (轻羽) — Authentic Windows x64 NSIS GUI Setup Script
; ==========================================================================
Unicode True
!include "MUI2.nsh"

Name "Plume Studio (轻羽)"
OutFile "${OUT_FILE}"
InstallDir "$PROGRAMFILES64\Plume Studio"
InstallDirRegKey HKCU "Software\PlumeStudio" ""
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

Section "Plume Studio Core" SecCore
  SetOutPath "$INSTDIR"
  File "${BIN_FILE}"
  File "${README_FILE}"

  WriteRegStr HKCU "Software\PlumeStudio" "" $INSTDIR
  WriteUninstaller "$INSTDIR\Uninstall.exe"

  CreateDirectory "$SMPROGRAMS\Plume Studio"
  CreateShortcut "$SMPROGRAMS\Plume Studio\Plume Studio (轻羽).lnk" "$INSTDIR\PlumeStudio.exe"
  CreateShortcut "$SMPROGRAMS\Plume Studio\Uninstall.lnk" "$INSTDIR\Uninstall.exe"
  CreateShortcut "$DESKTOP\Plume Studio (轻羽).lnk" "$INSTDIR\PlumeStudio.exe"

  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\PlumeStudio" "DisplayName" "Plume Studio (轻羽) 1.0.0"
  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\PlumeStudio" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\PlumeStudio" "Publisher" "Plume Studio Craft"
  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\PlumeStudio" "DisplayVersion" "1.0.0"
SectionEnd

Section "Uninstall"
  Delete "$INSTDIR\PlumeStudio.exe"
  Delete "$INSTDIR\README.md"
  Delete "$INSTDIR\Uninstall.exe"
  Delete "$DESKTOP\Plume Studio (轻羽).lnk"
  Delete "$SMPROGRAMS\Plume Studio\Plume Studio (轻羽).lnk"
  Delete "$SMPROGRAMS\Plume Studio\Uninstall.lnk"
  RMDir "$SMPROGRAMS\Plume Studio"
  RMDir "$INSTDIR"
  DeleteRegKey HKLM "Software\Microsoft\Windows\CurrentVersion\Uninstall\PlumeStudio"
  DeleteRegKey HKCU "Software\PlumeStudio"
SectionEnd
