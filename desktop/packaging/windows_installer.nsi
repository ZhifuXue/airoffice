; ==========================================================================
; AirOffice (轻氧办公) v1.2.0 — Native Offline Windows x64 NSIS GUI Installer
; User-level zero-UAC instant install ($LOCALAPPDATA\Programs\AirOffice),
; custom multi-size icon, Desktop/Start Menu shortcuts & Launch-on-Finish.
; ==========================================================================
Unicode True
!include "MUI2.nsh"

!ifndef APP_VERSION
  !define APP_VERSION "1.2.0"
!endif

Name "AirOffice (轻氧办公) ${APP_VERSION}"
OutFile "${OUT_FILE}"
InstallDir "$LOCALAPPDATA\Programs\AirOffice"
InstallDirRegKey HKCU "Software\AirOffice" ""
RequestExecutionLevel user
SetCompressor /SOLID lzma

!define MUI_ICON "${ICO_FILE}"
!define MUI_UNICON "${ICO_FILE}"
!define MUI_ABORTWARNING
!define MUI_FINISHPAGE_RUN "$INSTDIR\AirOffice.exe"
!define MUI_FINISHPAGE_RUN_TEXT "立即启动 AirOffice (轻氧办公) 本地离线桌面版"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "SimpChinese"
!insertmacro MUI_LANGUAGE "English"

VIProductVersion "${APP_VERSION}.0"
VIAddVersionKey /LANG=${LANG_SIMPCHINESE} "ProductName" "AirOffice (轻氧办公)"
VIAddVersionKey /LANG=${LANG_SIMPCHINESE} "CompanyName" "AirOffice Studio"
VIAddVersionKey /LANG=${LANG_SIMPCHINESE} "FileDescription" "AirOffice 轻氧办公 本地离线桌面安装包"
VIAddVersionKey /LANG=${LANG_SIMPCHINESE} "FileVersion" "${APP_VERSION}"
VIAddVersionKey /LANG=${LANG_SIMPCHINESE} "LegalCopyright" "MIT License - AirOffice Open Craft"

!macro RegisterAirOfficeExt EXT
  WriteRegStr HKCU "Software\Classes\${EXT}" "" "AirOffice.Document"
  WriteRegStr HKCU "Software\Classes\${EXT}\OpenWithProgids" "AirOffice.Document" ""
  WriteRegStr HKCU "Software\AirOffice\Capabilities\FileAssociations" "${EXT}" "AirOffice.Document"
  WriteRegStr HKCU "Software\Classes\Applications\AirOffice.exe\SupportedTypes" "${EXT}" ""
!macroend

!macro UnregisterAirOfficeExt EXT
  ReadRegStr $0 HKCU "Software\Classes\${EXT}" ""
  StrCmp $0 "AirOffice.Document" 0 +2
    DeleteRegValue HKCU "Software\Classes\${EXT}" ""
  DeleteRegValue HKCU "Software\Classes\${EXT}\OpenWithProgids" "AirOffice.Document"
!macroend

Section "AirOffice Native Desktop" SecCore
  nsExec::ExecToStack 'taskkill /F /IM AirOffice.exe'
  Pop $0
  Pop $1
  Sleep 400
  SetOutPath "$INSTDIR"
  File "${BIN_FILE}"
  File "${ICO_FILE}"
  File "${README_FILE}"

  WriteRegStr HKCU "Software\AirOffice" "" "$INSTDIR"
  WriteUninstaller "$INSTDIR\Uninstall.exe"

  ; Register AirOffice as default document handler (zero-UAC HKCU ProgID + Capabilities + OpenWith)
  WriteRegStr HKCU "Software\Classes\AirOffice.Document" "" "AirOffice 轻氧办公文档"
  WriteRegStr HKCU "Software\Classes\AirOffice.Document\DefaultIcon" "" "$INSTDIR\AirOffice.exe,0"
  WriteRegStr HKCU "Software\Classes\AirOffice.Document\shell\open\command" "" '"$INSTDIR\AirOffice.exe" "%1"'

  WriteRegStr HKCU "Software\Classes\Applications\AirOffice.exe" "FriendlyAppName" "AirOffice (轻氧办公)"
  WriteRegStr HKCU "Software\Classes\Applications\AirOffice.exe\DefaultIcon" "" "$INSTDIR\AirOffice.exe,0"
  WriteRegStr HKCU "Software\Classes\Applications\AirOffice.exe\shell\open\command" "" '"$INSTDIR\AirOffice.exe" "%1"'

  WriteRegStr HKCU "Software\AirOffice\Capabilities" "ApplicationName" "AirOffice (轻氧办公)"
  WriteRegStr HKCU "Software\AirOffice\Capabilities" "ApplicationDescription" "极简高定本地离线全能 Office 套件（Word / Excel / PPT / PDF / Markdown / JSON）"
  WriteRegStr HKCU "Software\RegisteredApplications" "AirOffice" "Software\AirOffice\Capabilities"

  !insertmacro RegisterAirOfficeExt ".docx"
  !insertmacro RegisterAirOfficeExt ".doc"
  !insertmacro RegisterAirOfficeExt ".docm"
  !insertmacro RegisterAirOfficeExt ".xlsx"
  !insertmacro RegisterAirOfficeExt ".xls"
  !insertmacro RegisterAirOfficeExt ".xlsm"
  !insertmacro RegisterAirOfficeExt ".csv"
  !insertmacro RegisterAirOfficeExt ".tsv"
  !insertmacro RegisterAirOfficeExt ".pptx"
  !insertmacro RegisterAirOfficeExt ".ppt"
  !insertmacro RegisterAirOfficeExt ".pptm"
  !insertmacro RegisterAirOfficeExt ".pdf"
  !insertmacro RegisterAirOfficeExt ".md"
  !insertmacro RegisterAirOfficeExt ".markdown"
  !insertmacro RegisterAirOfficeExt ".json"
  !insertmacro RegisterAirOfficeExt ".jsonc"
  !insertmacro RegisterAirOfficeExt ".jsonl"
  !insertmacro RegisterAirOfficeExt ".yaml"
  !insertmacro RegisterAirOfficeExt ".yml"
  !insertmacro RegisterAirOfficeExt ".xml"
  !insertmacro RegisterAirOfficeExt ".sql"
  !insertmacro RegisterAirOfficeExt ".toml"
  !insertmacro RegisterAirOfficeExt ".rtf"
  !insertmacro RegisterAirOfficeExt ".odt"
  !insertmacro RegisterAirOfficeExt ".ods"
  !insertmacro RegisterAirOfficeExt ".odp"

  ; Notify Windows Explorer immediately (SHCNE_ASSOCCHANGED = 0x08000000)
  System::Call 'shell32.dll::SHChangeNotify(i 0x08000000, i 0, i 0, i 0)'

  CreateDirectory "$SMPROGRAMS\AirOffice"
  CreateShortcut "$SMPROGRAMS\AirOffice\AirOffice (轻氧办公).lnk" "$INSTDIR\AirOffice.exe" "" "$INSTDIR\AirOffice.exe" 0
  CreateShortcut "$SMPROGRAMS\AirOffice\卸载 AirOffice.lnk" "$INSTDIR\Uninstall.exe" "" "$INSTDIR\Uninstall.exe" 0
  CreateShortcut "$DESKTOP\AirOffice (轻氧办公).lnk" "$INSTDIR\AirOffice.exe" "" "$INSTDIR\AirOffice.exe" 0

  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "DisplayName" "AirOffice (轻氧办公) ${APP_VERSION}"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "DisplayIcon" "$INSTDIR\AirOffice.exe,0"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "Publisher" "AirOffice Open Craft"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "DisplayVersion" "${APP_VERSION}"
  WriteRegDWORD HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "NoModify" 1
  WriteRegDWORD HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice" "NoRepair" 1
SectionEnd

Section "Uninstall"
  nsExec::ExecToStack 'taskkill /F /IM AirOffice.exe'
  Pop $0
  Pop $1
  Sleep 400
  Delete "$INSTDIR\AirOffice.exe"
  Delete "$INSTDIR\AirOffice.ico"
  Delete "$INSTDIR\README.md"
  Delete "$INSTDIR\Uninstall.exe"
  Delete "$DESKTOP\AirOffice (轻氧办公).lnk"
  Delete "$SMPROGRAMS\AirOffice\AirOffice (轻氧办公).lnk"
  Delete "$SMPROGRAMS\AirOffice\卸载 AirOffice.lnk"
  RMDir "$SMPROGRAMS\AirOffice"
  RMDir "$INSTDIR"

  !insertmacro UnregisterAirOfficeExt ".docx"
  !insertmacro UnregisterAirOfficeExt ".doc"
  !insertmacro UnregisterAirOfficeExt ".docm"
  !insertmacro UnregisterAirOfficeExt ".xlsx"
  !insertmacro UnregisterAirOfficeExt ".xls"
  !insertmacro UnregisterAirOfficeExt ".xlsm"
  !insertmacro UnregisterAirOfficeExt ".csv"
  !insertmacro UnregisterAirOfficeExt ".tsv"
  !insertmacro UnregisterAirOfficeExt ".pptx"
  !insertmacro UnregisterAirOfficeExt ".ppt"
  !insertmacro UnregisterAirOfficeExt ".pptm"
  !insertmacro UnregisterAirOfficeExt ".pdf"
  !insertmacro UnregisterAirOfficeExt ".md"
  !insertmacro UnregisterAirOfficeExt ".markdown"
  !insertmacro UnregisterAirOfficeExt ".json"
  !insertmacro UnregisterAirOfficeExt ".jsonc"
  !insertmacro UnregisterAirOfficeExt ".jsonl"
  !insertmacro UnregisterAirOfficeExt ".yaml"
  !insertmacro UnregisterAirOfficeExt ".yml"
  !insertmacro UnregisterAirOfficeExt ".xml"
  !insertmacro UnregisterAirOfficeExt ".sql"
  !insertmacro UnregisterAirOfficeExt ".toml"
  !insertmacro UnregisterAirOfficeExt ".rtf"
  !insertmacro UnregisterAirOfficeExt ".odt"
  !insertmacro UnregisterAirOfficeExt ".ods"
  !insertmacro UnregisterAirOfficeExt ".odp"

  DeleteRegKey HKCU "Software\Classes\AirOffice.Document"
  DeleteRegKey HKCU "Software\Classes\Applications\AirOffice.exe"
  DeleteRegValue HKCU "Software\RegisteredApplications" "AirOffice"
  DeleteRegKey HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\AirOffice"
  DeleteRegKey HKCU "Software\AirOffice"
  System::Call 'shell32.dll::SHChangeNotify(i 0x08000000, i 0, i 0, i 0)'
SectionEnd
