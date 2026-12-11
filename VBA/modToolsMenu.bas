Option Explicit

Sub ShowTools()
    Dim m As CommandBar

    On Error Resume Next
    Application.CommandBars("QuickTools").Delete
    On Error GoTo 0

    Set m = Application.CommandBars.Add( _
        "QuickTools", msoBarPopup, , True)

    With m.Controls.Add(msoControlButton)
        .Caption = "Check Row - Missing Text"
        .FaceId = 487
        .OnAction = "'" & ThisWorkbook.Name & "'!CheckRow"
    End With
    With m.Controls.Add(msoControlButton)
        .Caption = "Check Border"
        .OnAction = "'" & ThisWorkbook.Name & "'!CheckBorder"
    End With
    m.ShowPopup
End Sub

Sub CheckRow()
    Dim rg As Range, a As Variant, k As Variant
    Dim i As Long, j As Long, n As Long
    Dim nr As Long, nc As Long, s As Long
    Dim old As Boolean
    Dim buf As String, adr As String

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rg = Selection
    If rg.CountLarge > 1000000 Then
        MsgBox "Selection is too large"
        Exit Sub
    End If
    If rg.Areas.Count > 1 Then Exit Sub

    k = Application.InputBox("Enter text:", _
        "Check Row", Type:=2)
    If VarType(k) = vbBoolean Then Exit Sub
    If Len(k) = 0 Then Exit Sub

    old = Application.ScreenUpdating
    On Error GoTo Fail
    Application.ScreenUpdating = False
    ClearHighlight rg.Worksheet, ROW_TAG

    a = rg.Value2

    If Not IsArray(a) Then
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = rg.Value2
    End If

    nr = UBound(a, 1)
    nc = UBound(a, 2)

    For i = 1 To nr + 1
        j = 0
        If i <= nr Then
            For j = 1 To nc
                If Not IsError(a(i, j)) Then
                    If InStr(1, CStr(a(i, j)), _
                        k, vbTextCompare) > 0 Then Exit For
                End If
            Next j
        End If

        If j > nc Then
            n = n + 1
            If s = 0 Then s = i

        ElseIf s > 0 Then
            adr = rg.Rows(s).Resize(i - s).Address
            If Len(buf) + Len(adr) > 230 Then
                PaintRows rg.Worksheet.Range(buf)
                buf = ""
            End If

            If Len(buf) > 0 Then buf = buf & ","
            buf = buf & adr
            s = 0
        End If
    Next i

    If Len(buf) > 0 Then
        PaintRows rg.Worksheet.Range(buf)
    End If

    Application.ScreenUpdating = old
    MsgBox "NG Rows: " & n & "/" & nr
    Exit Sub
Fail:
    Application.ScreenUpdating = old
    MsgBox Err.Description

End Sub

Private Sub PaintRows(rg As Range)
    With rg.Areas(1).FormatConditions.Add(xlExpression, , ROW_TAG)
        .ModifyAppliesToRange rg
        .Interior.Color = vbYellow
        .StopIfTrue = False
        .SetFirstPriority
    End With
End Sub

Sub CheckBorder()
    Dim rg As Range, c As Range, p As Range
    Dim ws As Worksheet, hits As Range
    Dim e As Long, n As Long, v As Variant
    Dim addr As String, old As Boolean

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rg = Selection
    If rg.Areas.Count > 1 Then Exit Sub
    If rg.CountLarge > 50000 Then
        MsgBox "Selection is too large (max 50000 cells)"
        Exit Sub
    End If

    Set ws = rg.Worksheet
    old = Application.ScreenUpdating
    On Error GoTo Failed
    Application.ScreenUpdating = False
    ClearHighlight ws, BORDER_TAG

    For Each c In rg.Cells
        Set p = c
        If c.MergeCells Then
            Set p = c.MergeArea
            If c.Row <> p.Row Or c.Column <> p.Column Then GoTo SkipCell
            If Intersect(p, rg).CountLarge <> p.CountLarge Then GoTo SkipCell
        End If

        With p.Borders
            For e = xlEdgeLeft To xlEdgeRight
                v = .Item(e).LineStyle
                If IsNull(v) Or v = xlNone Then Exit For
            Next e
        End With

        If e <= xlEdgeRight Then
            addr = addr & "," & p.Address(0, 0)
            n = n + 1
            If Len(addr) >= 200 Or n Mod 256 = 0 Then
                AddHighlight ws, addr, hits, n Mod 256 = 0, BORDER_TAG, vbRed
            End If
        End If
SkipCell:
    Next c

    AddHighlight ws, addr, hits, True, BORDER_TAG, vbRed
    Application.ScreenUpdating = old
    MsgBox "Missing border: " & n
    Exit Sub
Failed:
    Application.ScreenUpdating = old
    MsgBox Err.Description
End Sub
