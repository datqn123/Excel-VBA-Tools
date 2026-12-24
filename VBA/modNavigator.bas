Option Explicit

Public Sub NavSave()
    On Error Resume Next
    If TypeName(Selection) <> "Range" Then Exit Sub
    frmNav.AddMark ActiveCell.MergeArea.Cells(1, 1)
End Sub

Public Sub NavToggle()
    On Error Resume Next
    If frmNav.Visible Then
        frmNav.Hide
    Else
        frmNav.Show vbModeless
    End If
End Sub

Public Sub ClearNavKeys()
    On Error Resume Next
    Application.OnKey "^%z"
    Application.OnKey "^%x"
    Unload frmNav
End Sub
