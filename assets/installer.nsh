; 기본 프로그램은 바꾸지 않고, 우클릭 메뉴에만 '엑셀 로컬로 열기'를 더한다
!macro elMenu EXT
  WriteRegStr SHCTX "Software\Classes\SystemFileAssociations\${EXT}\shell\ExcelLocal" "" "엑셀 로컬로 열기"
  WriteRegStr SHCTX "Software\Classes\SystemFileAssociations\${EXT}\shell\ExcelLocal" "Icon" "$INSTDIR\${APP_EXECUTABLE_FILENAME}"
  WriteRegStr SHCTX "Software\Classes\SystemFileAssociations\${EXT}\shell\ExcelLocal\command" "" '"$INSTDIR\${APP_EXECUTABLE_FILENAME}" "%1"'
!macroend
!macro customInstall
  !insertmacro elMenu ".xlsx"
  !insertmacro elMenu ".xlsm"
  !insertmacro elMenu ".xls"
  !insertmacro elMenu ".csv"
!macroend
!macro customUnInstall
  DeleteRegKey SHCTX "Software\Classes\SystemFileAssociations\.xlsx\shell\ExcelLocal"
  DeleteRegKey SHCTX "Software\Classes\SystemFileAssociations\.xlsm\shell\ExcelLocal"
  DeleteRegKey SHCTX "Software\Classes\SystemFileAssociations\.xls\shell\ExcelLocal"
  DeleteRegKey SHCTX "Software\Classes\SystemFileAssociations\.csv\shell\ExcelLocal"
!macroend
