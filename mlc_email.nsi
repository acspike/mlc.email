Unicode true
!include "LogicLib.nsh"
!include "x64.nsh"

!define PRODUCT "MLC Email COM"
!define VERSION "1.0.0"
!define UNINST_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\MLCEmailCOM"

Name "${PRODUCT}"
OutFile "dist\MLCEmailCOMInstaller-${VERSION}-x64.exe"
InstallDir "$PROGRAMFILES64\MLCEmailCOM"
RequestExecutionLevel admin
SetCompressor /SOLID lzma
VIProductVersion "${VERSION}.0"
VIAddVersionKey "ProductName" "${PRODUCT}"
VIAddVersionKey "FileDescription" "${PRODUCT} x64 Setup"
VIAddVersionKey "FileVersion" "${VERSION}"
VIAddVersionKey "ProductVersion" "${VERSION}"
VIAddVersionKey "LegalCopyright" "Copyright Aaron C. Spike"

Page instfiles
UninstPage uninstConfirm
UninstPage instfiles

Function .onInit
    ${IfNot} ${RunningX64}
        MessageBox MB_ICONSTOP "MLC Email COM requires 64-bit Windows." /SD IDOK
        SetErrorLevel 1
        Abort
    ${EndIf}
    SetRegView 32
    ReadRegStr $0 HKLM "${UNINST_KEY}" "UninstallString"
    ${If} $0 != ""
        MessageBox MB_ICONSTOP "Uninstall the previous 32-bit MLC Email COM from Windows Settings, then run this installer again." /SD IDOK
        SetErrorLevel 1
        Abort
    ${EndIf}
    SetRegView 64
    ReadRegStr $0 HKLM "${UNINST_KEY}" "InstallLocation"
    ${If} $0 != ""
        StrCpy $INSTDIR $0
    ${EndIf}
FunctionEnd

Section "Install"
    SetRegView 64
    SetOutPath "$INSTDIR"
    ClearErrors
    File "dist\mlc_email\mlc_email.exe"
    IfErrors install_failed
    File /r "dist\mlc_email\_internal"
    IfErrors install_failed
    WriteUninstaller "$INSTDIR\uninstall.exe"
    IfErrors install_failed

    ExecWait '$\"$INSTDIR\mlc_email.exe$\" /register' $0
    IfErrors install_failed
    StrCmp $0 0 +2
        Goto install_failed

    WriteRegStr HKLM "${UNINST_KEY}" "DisplayName" "${PRODUCT}"
    WriteRegStr HKLM "${UNINST_KEY}" "DisplayVersion" "${VERSION}"
    WriteRegStr HKLM "${UNINST_KEY}" "InstallLocation" "$INSTDIR"
    WriteRegStr HKLM "${UNINST_KEY}" "DisplayIcon" "$INSTDIR\mlc_email.exe"
    WriteRegStr HKLM "${UNINST_KEY}" "UninstallString" '$\"$INSTDIR\uninstall.exe$\"'
    WriteRegStr HKLM "${UNINST_KEY}" "QuietUninstallString" '$\"$INSTDIR\uninstall.exe$\" /S'
    WriteRegDWORD HKLM "${UNINST_KEY}" "NoModify" 1
    WriteRegDWORD HKLM "${UNINST_KEY}" "NoRepair" 1
    IfErrors install_failed
    Goto install_done

install_failed:
    MessageBox MB_ICONSTOP "Setup failed. Close applications using MLC Email COM and try again." /SD IDOK
    SetErrorLevel 1
    Abort
install_done:
SectionEnd

Section "Uninstall"
    SetRegView 64
    SetOutPath "$TEMP"
    ClearErrors
    IfFileExists "$INSTDIR\mlc_email.exe" 0 remove_files
    ExecWait '$\"$INSTDIR\mlc_email.exe$\" /unregister' $0
    IfErrors uninstall_failed
    StrCmp $0 0 +2
        Goto uninstall_failed
    Delete "$INSTDIR\mlc_email.exe"
    IfErrors uninstall_failed

remove_files:
    RMDir /r "$INSTDIR\_internal"
    IfErrors uninstall_failed
    DeleteRegKey HKLM "${UNINST_KEY}"
    Delete "$INSTDIR\uninstall.exe"
    RMDir "$INSTDIR"
    Goto uninstall_done

uninstall_failed:
    MessageBox MB_ICONSTOP "Uninstall could not finish. Close applications using MLC Email COM and try again." /SD IDOK
    SetErrorLevel 1
    Abort
uninstall_done:
SectionEnd
