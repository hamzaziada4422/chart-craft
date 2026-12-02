; Removes the PowerPoint add-in registration together with the app, so PowerPoint is not left
; showing a Chart Craft tab whose buttons do nothing. An update runs the old uninstaller too,
; so this only runs on a real uninstall.
!macro customUnInstall
  ${ifNot} ${isUpdated}
    DeleteRegValue HKCU "Software\Microsoft\Office\16.0\WEF\Developer" "6f1d2c9a-4b7e-4c1a-9d53-8e2a7b4c0f19"
    ClearErrors
    FileOpen $0 "$APPDATA\${PRODUCT_FILENAME}\powerpoint\thumbprint" r
    ${ifNot} ${Errors}
      FileRead $0 $1
      FileClose $0
      ${ifNot} $1 == ""
        nsExec::Exec '"$SYSDIR\certutil.exe" -user -delstore Root $1'
        Pop $2
      ${endIf}
    ${endIf}
    RMDir /r "$APPDATA\${PRODUCT_FILENAME}\powerpoint"
  ${endIf}
!macroend
