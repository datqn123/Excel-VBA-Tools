Option Explicit

Private Const HL_TAG As String = "=731902=731902"
Public Const ROW_TAG As String = "=731903=731903"

Sub SetHotKey()
    Dim wb As String
    wb = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
    Application.OnKey "^%q", wb & "HighlightText"
    Application.OnKey "^%w", wb & "NextHighlight"
    Application.OnKey "^%r", wb & "ResetHighlight"
    Application.OnKey "^%a", wb & "FillYellow"
    Application.OnKey "^%s", wb & "FillRed"
    Application.OnKey "^%d", wb & "FillGreen"
    Application.OnKey "^%f", wb & "FillOrange"
    Application.OnKey "^%z", wb & "NavSave"
    Application.OnKey "^%x", wb & "NavToggle"
End Sub

Sub NextHighlight()
    Dim fc As Object
    Dim c As Range, p As Range
    Dim first As Range, nxt As Range
    Dim k As Double, cur As Double
    Dim fk As Double, nk As Double
    Dim oldCol As Long
    Dim ar As Range, scan As Range
    Dim cr As Long, cc As Long
    Dim rr As Long, cl As Long

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub

    Set p = ActiveCell.MergeArea.Cells(1, 1)
    cur = p.Row * 16384# + p.Column
    cr = p.Row
    cc = p.Column

    For Each fc In ActiveSheet.Cells.FormatConditions
        If fc.Type = xlExpression Then
            If fc.Formula1 = HL_TAG Then
                For Each ar In fc.AppliesTo.Areas
                    Set scan = ar

                    If ar.CountLarge > 32 Then
                        If ar.MergeCells = False Then
                            Set scan = ar.Cells(1, 1)

                            rr = cr
                            cl = cc + 1

                            If rr < ar.Row Then
                                rr = ar.Row
                                cl = ar.Column
                            Else
                                If cl < ar.Column Then cl = ar.Column

                                If cl >= ar.Column + ar.Columns.Count Then
                                    rr = rr + 1
                                    cl = ar.Column
                                End If
                            End If

                            If rr < ar.Row + ar.Rows.Count Then
                                Set scan = Union(scan, ar.Worksheet.Cells(rr, cl))
                            End If
                        End If
                    End If

                    For Each c In scan.Cells
                        Set p = c.MergeArea.Cells(1, 1)
                        k = p.Row * 16384# + p.Column

                        If first Is Nothing Or k < fk Then
                            Set first = p
                            fk = k
                        End If

                        If k > cur Then
                            If nxt Is Nothing Or k < nk Then
                                Set nxt = p
                                nk = k
                            End If
                        End If
                    Next c
                Next ar
            End If
        End If
    Next fc

    If nxt Is Nothing Then Set nxt = first
    If nxt Is Nothing Then
        MsgBox "No other highlighted cell."
    Else
        oldCol = ActiveWindow.ScrollColumn
        Application.Goto nxt, False
        ActiveWindow.ScrollColumn = oldCol
    End If
End Sub

Sub HighlightText()
    Dim ws As Worksheet
    Dim f As Range, rg As Range
    Dim q As Variant, a As Variant
    Dim key As String
    Dim lr As Long, lc As Long
    Dim i As Long, R As Long, c As Long
    Dim bs As Long, n As Long
    Dim t As Double, oldScreen As Boolean
    Dim addr As String
    Dim hits As Range

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet

    q = Application.InputBox("Input text:", "Search", Type:=2)

    If VarType(q) = vbBoolean Then Exit Sub

    oldScreen = Application.ScreenUpdating
    On Error GoTo Failed

    t = Timer
    Application.ScreenUpdating = False
    ClearHighlight ws

    If Trim$(q) = "" Then GoTo Done
    key = StrConv(q, 10, 1041)

    Set f = ws.Range("A:BM").Find("*", , xlFormulas, xlPart, xlByRows, xlPrevious, False, False, False)
    If f Is Nothing Then GoTo Done
    lr = f.Row

    Set f = ws.Range("A:BM").Find("*", , xlFormulas, xlPart, xlByColumns, xlPrevious, False, False, False)
    If f Is Nothing Then GoTo Done
    lc = Application.Max(2, f.Column)

    bs = 50000 \ lc

    For i = ws.UsedRange.Row To lr Step bs
        Set rg = ws.Cells(i, 1).Resize(Application.Min(bs, lr - i + 1), lc)
        a = rg.Value2

        For R = 1 To UBound(a, 1)
            For c = 1 To lc
                Select Case VarType(a(R, c))
                    Case vbEmpty, vbError, vbNull
                    Case Else
                        If InStr(1, StrConv(CStr(a(R, c)), 10, 1041), key, vbBinaryCompare) > 0 Then
                            addr = addr & "," & rg.Cells(R, c).MergeArea.Address(0, 0)
                            n = n + 1

                            If Len(addr) >= 200 Or n Mod 512 = 0 Then
                                AddHighlight ws, addr, hits, n Mod 512 = 0
                            End If
                        End If
                End Select
            Next c
        Next R

        Erase a
    Next i

Done:
    AddHighlight ws, addr, hits, True
    Application.ScreenUpdating = oldScreen
    t = Timer - t
    If t < 0 Then t = t + 86400
    MsgBox n & " cell found." & vbCrLf & _
        Format(t, "0.00") & " sec."
    Exit Sub
Failed:
    Application.ScreenUpdating = oldScreen
    MsgBox Err.Description, vbExclamation
End Sub

Public Sub ClearHighlight(ws As Worksheet, Optional ByVal tag As String = HL_TAG)
    Dim i As Long, f As String
    With ws.Cells.FormatConditions
        For i = .Count To 1 Step -1
            If .Item(i).Type = xlExpression Then
                f = .Item(i).Formula1

                If f = tag Or (tag = "" And _
                    (f = HL_TAG Or f = ROW_TAG Or _
                    f = FILTER_TAG)) Then
                    .Item(i).Delete
                End If
            End If
        Next i
    End With
End Sub

Private Sub AddHighlight(ws As Worksheet, _
    ByRef addr As String, ByRef hits As Range, _
    ByVal paint As Boolean)
    If Len(addr) > 0 Then
        If hits Is Nothing Then
            Set hits = ws.Range(Mid$(addr, 2))
        Else
            Set hits = Union(hits, ws.Range(Mid$(addr, 2)))
        End If

        addr = ""
    End If

    If Not paint Then Exit Sub
    If hits Is Nothing Then Exit Sub

    With hits.Areas(1).FormatConditions.Add(xlExpression, , HL_TAG)
        .ModifyAppliesToRange hits
        .Interior.Color = vbYellow
        .StopIfTrue = False
        .SetFirstPriority
    End With
    Set hits = Nothing
End Sub

Public Sub ResetHighlight()
    Dim ws As Worksheet, c As Range
    Dim oldCol As Long
    Dim old As Boolean

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    Set c = ActiveCell
    oldCol = ActiveWindow.ScrollColumn

    old = Application.ScreenUpdating
    On Error GoTo Failed
    Application.ScreenUpdating = False

    RestoreFilteredRows ws, True
    FollowCell c, oldCol

    Application.ScreenUpdating = old
    Exit Sub
Failed:
    Application.ScreenUpdating = old
    MsgBox Err.Description
End Sub

Public Sub FollowCell(ByVal c As Range, ByVal oldCol As Long)
    On Error Resume Next
    If oldCol = 0 Then Exit Sub
    If Not c.Worksheet Is ActiveSheet Then Exit Sub
    If c.EntireRow.Hidden Then Exit Sub
    Application.Goto c, True
    ActiveWindow.ScrollColumn = oldCol
End Sub

Public Sub FillYellow()
    QuickFill RGB(255, 242, 204) ' Soft yellow
End Sub

Public Sub FillRed()
    QuickFill RGB(244, 204, 204) ' Soft red
End Sub

Public Sub FillGreen()
    QuickFill RGB(217, 234, 211) ' Soft green
End Sub

Public Sub FillOrange()
    QuickFill RGB(252, 229, 205) ' Soft orange
End Sub

Private Sub QuickFill(ByVal clr As Long)
    Dim rg As Range
    If TypeName(Selection) <> "Range" Then Exit Sub
    On Error GoTo Failed
    For Each rg In Selection.Areas
        With rg.Interior
            .Pattern = xlSolid
            .Color = clr
        End With
    Next rg
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub

Public Sub ClearFillKeys()
    Application.OnKey "^%a"
    Application.OnKey "^%s"
    Application.OnKey "^%d"
    Application.OnKey "^%f"
End Sub
