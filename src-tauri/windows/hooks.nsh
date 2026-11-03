; Installer additions for MeeBI.
;
; .meebi files open in MeeBI (set up by the installer itself). Spreadsheets (.xlsx, .xls, .xlsm,
; .ods, .csv, .tsv) get MeeBI added to their "Open with" list without taking over the default
; program, so Excel keeps opening them on double-click unless the user chooses otherwise.

!macro MEEBI_OPENWITH EXT
  WriteRegStr SHCTX "Software\Classes\${EXT}\OpenWithProgids" "MeeBI.Data" ""
!macroend

!macro MEEBI_OPENWITH_REMOVE EXT
  DeleteRegValue SHCTX "Software\Classes\${EXT}\OpenWithProgids" "MeeBI.Data"
!macroend

!macro NSIS_HOOK_PREINSTALL
  ; Check if an existing installation of MeeBI is detected
  ${If} ${FileExists} "$INSTDIR\${MAINBINARYNAME}.exe"
    MessageBox MB_YESNOCANCEL|MB_ICONQUESTION \
      "MeeBI is already installed on your system in:$\r$\n$INSTDIR$\r$\n$\r$\nChoose an option to proceed:$\r$\n$\r$\n* Click [YES] to UPDATE to the latest version (preserves all workbooks, custom formulas and settings).$\r$\n* Click [NO] to REPAIR file associations and application shortcuts.$\r$\n* Click [CANCEL] to perform a clean REINSTALL." \
      /SD IDYES \
      IDYES meebi_update \
      IDNO meebi_repair

    ; User chose CANCEL -> proceed with clean reinstall
    Goto meebi_reinstall

    meebi_repair:
      ; Call post-install macros to repair associations and shortcuts, then exit
      !insertmacro NSIS_HOOK_POSTINSTALL
      MessageBox MB_OK|MB_ICONINFORMATION "MeeBI has been successfully repaired! File associations and shortcuts are refreshed."
      Quit

    meebi_reinstall:
      ; Reinstall cleanly
      Delete "$INSTDIR\${MAINBINARYNAME}.exe"
      Goto meebi_done_check

    meebi_update:
      ; Continue normal update installation
      Goto meebi_done_check

    meebi_done_check:
  ${EndIf}
!macroend

!macro NSIS_HOOK_POSTINSTALL
  WriteRegStr SHCTX "Software\Classes\MeeBI.Data" "" "Spreadsheet (MeeBI)"
  WriteRegStr SHCTX "Software\Classes\MeeBI.Data\DefaultIcon" "" "$INSTDIR\${MAINBINARYNAME}.exe,0"
  WriteRegStr SHCTX "Software\Classes\MeeBI.Data\shell\open\command" "" '"$INSTDIR\${MAINBINARYNAME}.exe" "%1"'
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe" "FriendlyAppName" "MeeBI"
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe\shell\open\command" "" '"$INSTDIR\${MAINBINARYNAME}.exe" "%1"'
  !insertmacro MEEBI_OPENWITH ".xlsx"
  !insertmacro MEEBI_OPENWITH ".xlsm"
  !insertmacro MEEBI_OPENWITH ".xls"
  !insertmacro MEEBI_OPENWITH ".ods"
  !insertmacro MEEBI_OPENWITH ".csv"
  !insertmacro MEEBI_OPENWITH ".tsv"
  ; tell Explorer the file types changed
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
  ; offline Q&A: asked once (an update keeps the earlier answer). A silent install picks "later".
  ${IfNot} ${FileExists} "$INSTDIR\ai-setup"
    ; no labels here: this macro is also used by the repair path above
    StrCpy $1 "later"
    ${If} ${Cmd} `MessageBox MB_YESNO|MB_ICONQUESTION "MeeBI can answer questions about your data on this computer, even without the internet.$\r$\n$\r$\nIt needs a one-time download of about 2.5 GB.$\r$\n$\r$\n* Click [YES] to set it up now (it starts the first time MeeBI opens, with a progress bar).$\r$\n* Click [NO] to set it up later, quietly in the background while you work." /SD IDNO IDYES`
      StrCpy $1 "now"
    ${EndIf}
    FileOpen $0 "$INSTDIR\ai-setup" w
    FileWrite $0 $1
    FileClose $0
  ${EndIf}
!macroend

!macro NSIS_HOOK_POSTUNINSTALL
  Delete "$INSTDIR\ai-setup"
  ; the downloaded model lives in MeeBI's own data folder and goes with it
  RMDir /r "$LOCALAPPDATA\com.meeket.meebi\ai"
  !insertmacro MEEBI_OPENWITH_REMOVE ".xlsx"
  !insertmacro MEEBI_OPENWITH_REMOVE ".xlsm"
  !insertmacro MEEBI_OPENWITH_REMOVE ".xls"
  !insertmacro MEEBI_OPENWITH_REMOVE ".ods"
  !insertmacro MEEBI_OPENWITH_REMOVE ".csv"
  !insertmacro MEEBI_OPENWITH_REMOVE ".tsv"
  DeleteRegKey SHCTX "Software\Classes\MeeBI.Data"
  DeleteRegKey SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend
