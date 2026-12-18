Unicode True
!include "MUI2.nsh"
Name "NovaBill Universal"
OutFile "NovaBill-Universal-Setup-2.0.0.exe"
InstallDir "$LOCALAPPDATA\Programs\Novacraft\NovaBill"
RequestExecutionLevel user
SetCompressor /SOLID lzma
!define KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\NovaBillUniversal"
!define MUI_ABORTWARNING
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_RUN "$INSTDIR\NovaBill.exe"
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "English"
Section "NovaBill"
 SetOutPath "$INSTDIR"
 File "NovaBill.exe"
 File "PdfSharp.dll"
 File "QRCoder.dll"
 File "NOTICE.txt"
 WriteUninstaller "$INSTDIR\Uninstall.exe"
 CreateShortcut "$DESKTOP\NovaBill Universal.lnk" "$INSTDIR\NovaBill.exe"
 CreateShortcut "$SMPROGRAMS\NovaBill Universal.lnk" "$INSTDIR\NovaBill.exe"
 WriteRegStr HKCU "${KEY}" "DisplayName" "NovaBill Universal"
 WriteRegStr HKCU "${KEY}" "Publisher" "Novacraft Technology"
 WriteRegStr HKCU "${KEY}" "DisplayVersion" "2.0.0"
 WriteRegStr HKCU "${KEY}" "DisplayIcon" "$INSTDIR\NovaBill.exe"
 WriteRegStr HKCU "${KEY}" "UninstallString" '$\"$INSTDIR\Uninstall.exe$\"'
SectionEnd
Section "Uninstall"
 Delete "$DESKTOP\NovaBill Universal.lnk"
 Delete "$SMPROGRAMS\NovaBill Universal.lnk"
 Delete "$INSTDIR\NovaBill.exe"
 Delete "$INSTDIR\PdfSharp.dll"
 Delete "$INSTDIR\QRCoder.dll"
 Delete "$INSTDIR\NOTICE.txt"
 Delete "$INSTDIR\Uninstall.exe"
 RMDir "$INSTDIR"
 DeleteRegKey HKCU "${KEY}"
SectionEnd
