!macro customUnInstall
  ; Remove every fiche created by the application. The data folder lives on
  ; the Desktop, not in AppData, so electron-builder cannot remove it alone.
  RMDIR /r "$DESKTOP\Fiches Alg Telecom"

  ; Electron's own user data (session, cache, local storage).
  RMDIR /r "$APPDATA\fiches-alg-telecom"
  RMDIR /r "$LOCALAPPDATA\fiches-alg-telecom"
!macroend
