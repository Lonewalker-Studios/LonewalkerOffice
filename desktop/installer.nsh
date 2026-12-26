; The download is kept for an auto-updater, which this app doesn't have. Don't leave it on people's disks.
!macro customInstall
  SetShellVarContext current
  Delete "$LOCALAPPDATA\${APP_PACKAGE_STORE_FILE}"
  RMDir "$LOCALAPPDATA\lonewalker-office-updater"
  ${if} $installMode == "all"
    SetShellVarContext all
  ${endif}
!macroend
