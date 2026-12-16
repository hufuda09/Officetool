; NSIS installer - Office Pi
; Build (Windows or Linux):  makensis installer/OfficeToPdf.nsi
; Expects compiled files in build\OfficeToPdf and build\OfficePdfAddin

Unicode true
SetCompressor /SOLID lzma
RequestExecutionLevel user

!define APPNAME   "Office Pi"
!ifndef VERSION
  !define VERSION "2.5.1"
!endif
!define CLSID     "{CCE93035-63DF-4C6E-AA2E-695D0944A668}"
!define PROGID    "OfficeToPdf.Addin"
!define ASSEMBLY  "OfficePdfAddin, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
!define MENUTEXT  "Convert to PDF"
!define COMBINETEXT "Combine PDF"
!define PRINTTEXT "Print PDF"
!define UNINSTKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\OfficeToPdf"

Name "${APPNAME}"
OutFile "..\dist\OfficePi-Setup-${VERSION}.exe"
InstallDir "$LOCALAPPDATA\Programs\OfficeToPdf"
BrandingText "${APPNAME} ${VERSION}"
VIProductVersion "${VERSION}.0"
VIAddVersionKey "ProductName" "${APPNAME}"
VIAddVersionKey "FileDescription" "${APPNAME} Setup"
VIAddVersionKey "FileVersion" "${VERSION}"
VIAddVersionKey "LegalCopyright" "MIT"

!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "x64.nsh"

!define MUI_ICON   "..\assets\app.ico"
!define MUI_UNICON "..\assets\app.ico"
!define MUI_ABORTWARNING
!define MUI_WELCOMEPAGE_TEXT "Bộ cài sẽ thêm:$\r$\n$\r$\n• Nhóm nút 'PDF nhanh' vào tab Home của Word và Excel$\r$\n• Mục '${MENUTEXT}' khi chuột phải vào file Word/Excel (chọn được nhiều file)$\r$\n• Mục chuyển cả thư mục sang PDF$\r$\n• Mục '${COMBINETEXT}': gộp nhiều file PDF/Word/Excel thành 1 file PDF$\r$\n• Máy in ảo 'Hufuda Printer': in từ mọi phần mềm ra PDF$\r$\n• Mục '${PRINTTEXT}': in nhiều file PDF/Word/Excel theo thứ tự, chọn máy in, khổ giấy, tỉ lệ, số bản, in 2 mặt$\r$\n$\r$\nCần Microsoft Office 2010 trở lên. Không cần quyền Administrator."
!define MUI_FINISHPAGE_TEXT "Đã cài xong.$\r$\n$\r$\nMở lại Word/Excel để thấy nhóm 'PDF nhanh' ở tab Home.$\r$\nTrên Windows 11, mục '${MENUTEXT}' nằm trong 'Show more options' (hoặc giữ Shift khi chuột phải)."

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_COMPONENTS
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_RUN "$INSTDIR\OfficeToPdf.exe"
!define MUI_FINISHPAGE_RUN_TEXT "Xem Giới thiệu & Hướng dẫn"
!define MUI_FINISHPAGE_RUN_PARAMETERS "--help"
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "Vietnamese"

; ---------------------------------------------------------------
Var CodeBase

Function SlashPath ; in: $0, out: $0 (backslashes -> forward slashes)
  Push $1
  Push $2
  Push $3
  StrCpy $1 ""
  StrCpy $2 0
  loop:
    StrCpy $3 $0 1 $2
    StrCmp $3 "" done
    StrCmp $3 "\" 0 +2
      StrCpy $3 "/"
    StrCpy $1 "$1$3"
    IntOp $2 $2 + 1
    Goto loop
  done:
  StrCpy $0 $1
  Pop $3
  Pop $2
  Pop $1
FunctionEnd

!macro CloseOfficeApps
  check:
  FindWindow $0 "OpusApp"
  FindWindow $1 "XLMAIN"
  ${If} $0 <> 0
  ${OrIf} $1 <> 0
    MessageBox MB_RETRYCANCEL|MB_ICONEXCLAMATION "Hãy đóng tất cả cửa sổ Word và Excel rồi bấm Retry." IDRETRY check
    Abort
  ${EndIf}
!macroend

!macro FileMenu EXT
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdf" "" "${MENUTEXT}"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdf" "Icon" "$INSTDIR\OfficeToPdf.exe,0"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdf" "MultiSelectModel" "Player"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdf\command" "" '"$INSTDIR\OfficeToPdf.exe" "%1"'
  !insertmacro CombineMenu "${EXT}"
!macroend

!macro CombineMenu EXT
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfCombine" "" "${COMBINETEXT}"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfCombine" "Icon" "$INSTDIR\OfficeToPdf.exe,0"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfCombine" "MultiSelectModel" "Player"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfCombine\command" "" '"$INSTDIR\OfficeToPdf.exe" --combine "%1"'
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfPrint" "" "${PRINTTEXT}"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfPrint" "Icon" "imageres.dll,-51"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfPrint" "MultiSelectModel" "Player"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfPrint\command" "" '"$INSTDIR\OfficeToPdf.exe" --print "%1"'
!macroend

!macro RemoveFileMenu EXT
  DeleteRegKey HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdf"
  DeleteRegKey HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfCombine"
  DeleteRegKey HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\OfficeToPdfPrint"
!macroend

!macro AllExts MACRO
  !insertmacro ${MACRO} ".doc"
  !insertmacro ${MACRO} ".docx"
  !insertmacro ${MACRO} ".docm"
  !insertmacro ${MACRO} ".dotx"
  !insertmacro ${MACRO} ".rtf"
  !insertmacro ${MACRO} ".odt"
  !insertmacro ${MACRO} ".xls"
  !insertmacro ${MACRO} ".xlsx"
  !insertmacro ${MACRO} ".xlsm"
  !insertmacro ${MACRO} ".xlsb"
  !insertmacro ${MACRO} ".ods"
!macroend

Function WriteRegistration
  ; ----- COM add-in registration (per user) -----
  WriteRegStr HKCU "Software\Classes\${PROGID}" "" "OfficePdfAddin.Addin"
  WriteRegStr HKCU "Software\Classes\${PROGID}\CLSID" "" "${CLSID}"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}" "" "OfficePdfAddin.Addin"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\ProgId" "" "${PROGID}"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}" "" ""
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32" "" "mscoree.dll"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32" "ThreadingModel" "Both"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32" "Class" "OfficePdfAddin.Addin"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32" "Assembly" "${ASSEMBLY}"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32" "RuntimeVersion" "v4.0.30319"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32" "CodeBase" "$CodeBase"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32\1.0.0.0" "Class" "OfficePdfAddin.Addin"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32\1.0.0.0" "Assembly" "${ASSEMBLY}"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32\1.0.0.0" "RuntimeVersion" "v4.0.30319"
  WriteRegStr HKCU "Software\Classes\CLSID\${CLSID}\InprocServer32\1.0.0.0" "CodeBase" "$CodeBase"

  ; ----- load in Word and Excel at startup -----
  WriteRegStr   HKCU "Software\Microsoft\Office\Word\Addins\${PROGID}" "FriendlyName" "${APPNAME}"
  WriteRegStr   HKCU "Software\Microsoft\Office\Word\Addins\${PROGID}" "Description" "Xuất PDF nhanh"
  WriteRegDWORD HKCU "Software\Microsoft\Office\Word\Addins\${PROGID}" "LoadBehavior" 3
  WriteRegStr   HKCU "Software\Microsoft\Office\Excel\Addins\${PROGID}" "FriendlyName" "${APPNAME}"
  WriteRegStr   HKCU "Software\Microsoft\Office\Excel\Addins\${PROGID}" "Description" "Xuất PDF nhanh"
  WriteRegDWORD HKCU "Software\Microsoft\Office\Excel\Addins\${PROGID}" "LoadBehavior" 3

  ; ----- Explorer right-click menu -----
  !insertmacro AllExts FileMenu
  !insertmacro CombineMenu ".pdf"
  WriteRegStr HKCU "Software\Classes\Directory\shell\OfficeToPdf" "" "Convert Word/Excel in folder to PDF"
  WriteRegStr HKCU "Software\Classes\Directory\shell\OfficeToPdf" "Icon" "$INSTDIR\OfficeToPdf.exe,0"
  WriteRegStr HKCU "Software\Classes\Directory\shell\OfficeToPdf\command" "" '"$INSTDIR\OfficeToPdf.exe" "%1"'

FunctionEnd

Function .onInit
  ReadRegDWORD $0 HKLM "SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" "Release"
  ${If} $0 < 528040
    MessageBox MB_OK|MB_ICONSTOP "Máy cần .NET Framework 4.8 (Windows 10/11 đã có sẵn).$\r$\nHãy cài .NET Framework 4.8 từ Microsoft rồi chạy lại bộ cài."
    Abort
  ${EndIf}
FunctionEnd

Section "Office Pi (bắt buộc)" SecMain
  SectionIn RO
  !insertmacro CloseOfficeApps
  nsExec::Exec 'taskkill /IM OfficeToPdf.exe /F'
  Pop $0
  SetOutPath "$INSTDIR"
  File "..\build\OfficeToPdf\OfficeToPdf.exe"
  File "..\build\OfficeToPdf\OfficeToPdf.exe.config"
  File "..\build\OfficeToPdf\*.dll"
  File "..\build\OfficePdfAddin\OfficePdfAddin.dll"
  File "..\README.md"
  ; PDFium (PDF engine used for printing), one copy per process bitness
  SetOutPath "$INSTDIR\x64"
  File "..\build\OfficeToPdf\x64\pdfium.dll"
  SetOutPath "$INSTDIR\x86"
  File "..\build\OfficeToPdf\x86\pdfium.dll"
  ; Ghostscript: Hufuda Printer PostScript jobs -> vector PDF (64-bit Windows only)
  ${If} ${RunningX64}
    SetOutPath "$INSTDIR\gs"
    File "..\build\gs\*.*"
  ${EndIf}
  SetOutPath "$INSTDIR"
  WriteUninstaller "$INSTDIR\Uninstall.exe"

  StrCpy $0 "$INSTDIR\OfficePdfAddin.dll"
  Call SlashPath
  StrCpy $CodeBase "file:///$0"
  ; Write to both registry views so 32-bit and 64-bit Office both see it.
  SetRegView 32
  Call WriteRegistration
  ${If} ${RunningX64}
    SetRegView 64
    Call WriteRegistration
    SetRegView 32
  ${EndIf}

  ; ----- Start menu + uninstall entry -----
  Delete "$SMPROGRAMS\Office to PDF.lnk" ; shortcut from versions before the rename
  CreateShortcut "$SMPROGRAMS\${APPNAME}.lnk" "$INSTDIR\OfficeToPdf.exe" "" "$INSTDIR\OfficeToPdf.exe" 0 SW_SHOWNORMAL "" "Giới thiệu, hướng dẫn và các chức năng"
  CreateShortcut "$SMPROGRAMS\Combine PDF.lnk" "$INSTDIR\OfficeToPdf.exe" "--combine"
  CreateShortcut "$SMPROGRAMS\Print PDF.lnk" "$INSTDIR\OfficeToPdf.exe" "--print"
  WriteRegStr   HKCU "${UNINSTKEY}" "DisplayName" "${APPNAME}"
  WriteRegStr   HKCU "${UNINSTKEY}" "DisplayVersion" "${VERSION}"
  WriteRegStr   HKCU "${UNINSTKEY}" "Publisher" "${APPNAME}"
  WriteRegStr   HKCU "${UNINSTKEY}" "DisplayIcon" "$INSTDIR\OfficeToPdf.exe"
  WriteRegStr   HKCU "${UNINSTKEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr   HKCU "${UNINSTKEY}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegDWORD HKCU "${UNINSTKEY}" "NoModify" 1
  WriteRegDWORD HKCU "${UNINSTKEY}" "NoRepair" 1

  ; refresh Explorer
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
SectionEnd

Section "Máy in ảo Hufuda Printer (cần quyền Administrator)" SecPrinter
  DetailPrint "Đang cài máy in ảo Hufuda Printer (Windows sẽ hỏi quyền Administrator)..."
  ExecWait '"$INSTDIR\OfficeToPdf.exe" --install-printer --quiet' $0
  ${If} $0 == 0
    WriteRegDWORD HKCU "${UNINSTKEY}" "HufudaPrinter" 1
    WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Run" "OfficeToPdfPrinterAgent" '"$INSTDIR\OfficeToPdf.exe" --printer-agent'
    Exec '"$INSTDIR\OfficeToPdf.exe" --printer-agent'
    DetailPrint "Đã cài Hufuda Printer."
  ${Else}
    DetailPrint "Không cài được Hufuda Printer (mã $0). Có thể cài lại sau trong Giới thiệu & Hướng dẫn."
  ${EndIf}
SectionEnd

!insertmacro MUI_FUNCTION_DESCRIPTION_BEGIN
  !insertmacro MUI_DESCRIPTION_TEXT ${SecMain} "Chuyển Word/Excel sang PDF, Gộp PDF, In PDF, nút trong Word/Excel và menu chuột phải."
  !insertmacro MUI_DESCRIPTION_TEXT ${SecPrinter} "Thêm máy in ảo 'Hufuda Printer': in từ bất kỳ phần mềm nào ra file PDF. Windows sẽ hỏi quyền Administrator."
!insertmacro MUI_FUNCTION_DESCRIPTION_END

Function un.RemoveRegistration
  DeleteRegKey HKCU "Software\Microsoft\Office\Word\Addins\${PROGID}"
  DeleteRegKey HKCU "Software\Microsoft\Office\Excel\Addins\${PROGID}"
  DeleteRegKey HKCU "Software\Classes\CLSID\${CLSID}"
  DeleteRegKey HKCU "Software\Classes\${PROGID}"
  !insertmacro AllExts RemoveFileMenu
  DeleteRegKey HKCU "Software\Classes\SystemFileAssociations\.pdf\shell\OfficeToPdfCombine"
  DeleteRegKey HKCU "Software\Classes\SystemFileAssociations\.pdf\shell\OfficeToPdfPrint"
  DeleteRegKey HKCU "Software\Classes\Directory\shell\OfficeToPdf"
  DeleteRegKey HKCU "${UNINSTKEY}"
FunctionEnd

Section "Uninstall"
  !insertmacro CloseOfficeApps
  nsExec::Exec 'taskkill /IM OfficeToPdf.exe /F'
  Pop $0
  DeleteRegValue HKCU "Software\Microsoft\Windows\CurrentVersion\Run" "OfficeToPdfPrinterAgent"
  ReadRegDWORD $0 HKCU "${UNINSTKEY}" "HufudaPrinter"
  ${If} $0 == 1
    ExecWait '"$INSTDIR\OfficeToPdf.exe" --remove-printer --quiet'
  ${EndIf}
  SetRegView 32
  Call un.RemoveRegistration
  ${If} ${RunningX64}
    SetRegView 64
    Call un.RemoveRegistration
    SetRegView 32
  ${EndIf}
  Delete "$SMPROGRAMS\${APPNAME}.lnk"
  Delete "$SMPROGRAMS\Combine PDF.lnk"
  Delete "$SMPROGRAMS\Print PDF.lnk"
  Delete "$INSTDIR\*.dll"
  Delete "$INSTDIR\OfficeToPdf.exe"
  Delete "$INSTDIR\OfficeToPdf.exe.config"
  Delete "$INSTDIR\README.md"
  Delete "$INSTDIR\Uninstall.exe"
  Delete "$INSTDIR\x64\pdfium.dll"
  Delete "$INSTDIR\x86\pdfium.dll"
  RMDir "$INSTDIR\x64"
  RMDir "$INSTDIR\x86"
  Delete "$INSTDIR\gs\*.*"
  RMDir "$INSTDIR\gs"
  RMDir "$INSTDIR"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
SectionEnd
