Private Sub Workbook_Open()
    SetHotKey
    Application.OnKey "^%m", _
        "'" & ThisWorkbook.Name & "'!ShowTools"
End Sub

Private Sub Workbook_AddinInstall()
    SetHotKey
    Application.OnKey "^%m", _
        "'" & ThisWorkbook.Name & "'!ShowTools"
End Sub

Private Sub Workbook_AddinUninstall()
    Unload frmFilter
    ClearFillKeys
    ClearNavKeys
    Application.OnKey "^%q"
    Application.OnKey "^%w"
    Application.OnKey "^%r"
    Application.OnKey "^%m"
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Unload frmFilter
    ClearFillKeys
    ClearNavKeys
    Application.OnKey "^%q"
    Application.OnKey "^%w"
    Application.OnKey "^%r"
    Application.OnKey "^%m"
End Sub
