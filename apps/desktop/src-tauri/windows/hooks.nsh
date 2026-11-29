; Office Zero additions to the Tauri NSIS installer.
;
; File associations are opt-in. After the files are installed, one extra page
; offers three checkboxes, all unticked. Nothing is registered unless the user
; ticks a box, and a silent install (/S) or an update registers nothing.
; Uninstalling removes whatever was registered and restores what was there before.

!include nsDialogs.nsh
!include LogicLib.nsh

Var OzAssocWord
Var OzAssocExcel
Var OzAssocPowerPoint

!define OZ_CLASS_WORD "OfficeZero.Document"
!define OZ_CLASS_EXCEL "OfficeZero.Spreadsheet"
!define OZ_CLASS_POWERPOINT "OfficeZero.Presentation"

; Registers one extension to open with Office Zero and remembers that it did.
!macro OZ_ASSOCIATE EXT CLASS DESCRIPTION
  !insertmacro APP_ASSOCIATE "${EXT}" "${CLASS}" "${DESCRIPTION}" \
    "$\"$INSTDIR\${MAINBINARYNAME}.exe$\",0" \
    "Open with ${PRODUCTNAME}" \
    "$\"$INSTDIR\${MAINBINARYNAME}.exe$\" $\"%1$\""
  WriteRegStr SHCTX "${MANUPRODUCTKEY}\Associations" "${EXT}" "${CLASS}"
!macroend

; Undoes OZ_ASSOCIATE, but only for an extension this installer registered.
!macro OZ_UNASSOCIATE EXT CLASS
  ReadRegStr $R1 SHCTX "${MANUPRODUCTKEY}\Associations" "${EXT}"
  ${If} $R1 == "${CLASS}"
    ; Hand the extension back only if it still points at Office Zero.
    ReadRegStr $R2 SHCTX "Software\Classes\.${EXT}" ""
    ${If} $R2 == "${CLASS}"
      ReadRegStr $R0 SHCTX "Software\Classes\.${EXT}" "${CLASS}_backup"
      WriteRegStr SHCTX "Software\Classes\.${EXT}" "" "$R0"
    ${EndIf}
    DeleteRegValue SHCTX "Software\Classes\.${EXT}" "${CLASS}_backup"
    DeleteRegValue SHCTX "${MANUPRODUCTKEY}\Associations" "${EXT}"
  ${EndIf}
!macroend

; This hook is inserted at the top level, just before the finish page, which
; makes it the place to add a page between "Installing" and "Finish".
!macro NSIS_HOOK_PREFINISHPAGE
  Page custom OzAssociationsPage OzAssociationsLeave

  Function OzAssociationsPage
    ; No questions during a passive install or an update.
    ${If} $PassiveMode = 1
    ${OrIf} $UpdateMode = 1
      Abort
    ${EndIf}

    !insertmacro MUI_HEADER_TEXT "Open files with ${PRODUCTNAME}" "Optional. Nothing is changed unless you tick a box."
    nsDialogs::Create 1018
    Pop $0
    ${If} $0 == error
      Abort
    ${EndIf}

    ${NSD_CreateLabel} 0 0 100% 28u "Tick the kinds of file you would like ${PRODUCTNAME} to open. Windows may still ask you to confirm your choice the first time you open one."
    Pop $0

    ${NSD_CreateCheckbox} 0 40u 100% 12u "Word documents (.docx)"
    Pop $OzAssocWord
    ${NSD_CreateCheckbox} 0 58u 100% 12u "Excel workbooks (.xlsx)"
    Pop $OzAssocExcel
    ${NSD_CreateCheckbox} 0 76u 100% 12u "PowerPoint presentations (.pptx)"
    Pop $OzAssocPowerPoint

    ${NSD_CreateLabel} 0 100u 100% 20u "You can change this at any time in Windows Settings, under Apps, Default apps."
    Pop $0

    nsDialogs::Show
  FunctionEnd

  Function OzAssociationsLeave
    StrCpy $1 0

    ${NSD_GetState} $OzAssocWord $0
    ${If} $0 == ${BST_CHECKED}
      !insertmacro OZ_ASSOCIATE "docx" "${OZ_CLASS_WORD}" "Word document"
      StrCpy $1 1
    ${EndIf}

    ${NSD_GetState} $OzAssocExcel $0
    ${If} $0 == ${BST_CHECKED}
      !insertmacro OZ_ASSOCIATE "xlsx" "${OZ_CLASS_EXCEL}" "Excel workbook"
      StrCpy $1 1
    ${EndIf}

    ${NSD_GetState} $OzAssocPowerPoint $0
    ${If} $0 == ${BST_CHECKED}
      !insertmacro OZ_ASSOCIATE "pptx" "${OZ_CLASS_POWERPOINT}" "PowerPoint presentation"
      StrCpy $1 1
    ${EndIf}

    ; Tell Explorer that associations changed, so icons and menus update.
    ${If} $1 = 1
      System::Call 'shell32::SHChangeNotify(i ${SHCNE_ASSOCCHANGED}, i ${SHCNF_FLUSH}, p 0, p 0)'
    ${EndIf}
  FunctionEnd
!macroend

; Runs at the start of the uninstall, before the installer removes its own
; registry keys. An update runs the old uninstaller too, and must leave the
; user's choices alone.
!macro NSIS_HOOK_PREUNINSTALL
  ${If} $UpdateMode <> 1
  !insertmacro OZ_UNASSOCIATE "docx" "${OZ_CLASS_WORD}"
  !insertmacro OZ_UNASSOCIATE "xlsx" "${OZ_CLASS_EXCEL}"
  !insertmacro OZ_UNASSOCIATE "pptx" "${OZ_CLASS_POWERPOINT}"
  DeleteRegKey SHCTX "Software\Classes\${OZ_CLASS_WORD}"
  DeleteRegKey SHCTX "Software\Classes\${OZ_CLASS_EXCEL}"
  DeleteRegKey SHCTX "Software\Classes\${OZ_CLASS_POWERPOINT}"
  DeleteRegKey SHCTX "${MANUPRODUCTKEY}\Associations"
  System::Call 'shell32::SHChangeNotify(i ${SHCNE_ASSOCCHANGED}, i ${SHCNF_FLUSH}, p 0, p 0)'
  ${EndIf}
!macroend
