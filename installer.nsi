Unicode true
!include MUI2.nsh
Name "页间 PageWeave"
OutFile "release\PageWeave-Setup-x64.exe"
InstallDir "$LOCALAPPDATA\Programs\PageWeave"
RequestExecutionLevel user
SetCompressor zlib
!define MUI_ICON "assets\icon.ico"
!define MUI_UNICON "assets\icon.ico"
!define MUI_ABORTWARNING
!define MUI_FINISHPAGE_RUN "$INSTDIR\PageWeave.exe"
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_COMPONENTS
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "SimpChinese"
Section "页间 PageWeave" Main
 SectionIn RO
 SetOutPath "$INSTDIR"
 File /r "release\PageWeave\*.*"
 WriteUninstaller "$INSTDIR\Uninstall.exe"
 WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PageWeave" "DisplayName" "页间 PageWeave"
 WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PageWeave" "DisplayVersion" "0.2.2"
 WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PageWeave" "DisplayIcon" "$INSTDIR\PageWeave.exe"
 WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PageWeave" "UninstallString" '"$INSTDIR\Uninstall.exe"'
 CreateShortcut "$SMPROGRAMS\页间 PageWeave.lnk" "$INSTDIR\PageWeave.exe"
SectionEnd
Section "桌面快捷方式" Icon
 CreateShortcut "$DESKTOP\页间 PageWeave.lnk" "$INSTDIR\PageWeave.exe"
SectionEnd
!macro Assoc ext
 Section /o "将页间添加到 .${ext} 的打开方式" Assoc${ext}
 WriteRegStr HKCU "Software\Classes\PageWeave.${ext}" "" "PageWeave ${ext}"
 WriteRegStr HKCU "Software\Classes\PageWeave.${ext}\shell\open\command" "" '"$INSTDIR\PageWeave.exe" "%1"'
 WriteRegStr HKCU "Software\Classes\.${ext}\OpenWithProgids" "PageWeave.${ext}" ""
 SectionEnd
!macroend
!insertmacro Assoc docx
!insertmacro Assoc xlsx
!insertmacro Assoc pptx
!insertmacro Assoc pdf
!insertmacro Assoc txt
!insertmacro Assoc pwmap
!macro NoAssoc ext
 DeleteRegValue HKCU "Software\Classes\.${ext}\OpenWithProgids" "PageWeave.${ext}"
 DeleteRegKey HKCU "Software\Classes\PageWeave.${ext}"
!macroend
Section "Uninstall"
 !insertmacro NoAssoc docx
 !insertmacro NoAssoc xlsx
 !insertmacro NoAssoc pptx
 !insertmacro NoAssoc pdf
 !insertmacro NoAssoc txt
 !insertmacro NoAssoc pwmap
 DeleteRegKey HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PageWeave"
 Delete "$SMPROGRAMS\页间 PageWeave.lnk"
 Delete "$DESKTOP\页间 PageWeave.lnk"
 !include "work\uninstall-files.nsh"
 Delete "$INSTDIR\Uninstall.exe"
 RMDir "$INSTDIR"
SectionEnd
