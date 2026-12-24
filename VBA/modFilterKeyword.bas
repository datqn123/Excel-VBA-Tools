Option Explicit

Private Const BLOCK_ROWS As Long = 512

Public Sub FilterByKeyword()
    Dim wb As Workbook, ws As Worksheet
    Dim rs As Worksheet, sh As Object
    Dim ur As Range, rg As Range, ma As Range
    Dim key As String, adr As String
    Dim colName As String, msg As String
    Dim a As Variant, v As Variant, m As Variant
    Dim choice As Variant, mode As Long
    Dim cmp As VbCompareMethod
    Dim col As Long, last As Long
    Dim r As Long, first As Long, e As Long
    Dim nextRow As Long, n As Long
    Dim outRow As Long
    Dim buf(1 To BLOCK_ROWS, 1 To 3) As Variant
    Dim oldScreen As Boolean, oldEvents As Boolean
    Dim selected() As Boolean
    Dim ar As Range, c As Long
    Dim prevCol As Long, startRow As Long
    Dim s As String, p As Long, q As Long

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub

    Set ws = ActiveSheet
    Set wb = ws.Parent

    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    On Error GoTo Failed

    If TypeName(Selection) <> "Range" Then Exit Sub

    ReDim selected(1 To ws.Columns.Count)

    For Each ar In Selection.Areas
        For c = ar.Column To ar.Column + ar.Columns.Count - 1
            selected(c) = True
        Next c
    Next ar

    If wb.ProtectStructure Then
        MsgBox "Workbook is protected"
        Exit Sub
    End If

    For Each sh In wb.Sheets
        If LCase$(sh.Name) = "result filter" Then
            MsgBox "Result filter already exists"
            Exit Sub
        End If
    Next sh

    key = PromptText("Enter keyword:", "Filter by keyword")
    If Len(Trim$(key)) = 0 Then Exit Sub

    choice = Application.InputBox( _
        "1. Prefix" & vbCrLf & _
        "2. Contains" & vbCrLf & _
        "3. Exact" & vbCrLf & _
        "4. Extract Until Space", "Search mode", 1, Type:=1)

    If VarType(choice) = vbBoolean Then Exit Sub

    Select Case choice
        Case 1, 2, 3, 4
            mode = CLng(choice)
        Case Else
            MsgBox "Invalid search mode"
            Exit Sub
    End Select

    If mode = 4 And InStr(key, " ") > 0 Then
        MsgBox "Keyword must not contain spaces"
        Exit Sub
    End If

    choice = MsgBox("Case-sensitive?", _
        vbYesNoCancel + vbQuestion + vbDefaultButton2)

    If choice = vbCancel Then Exit Sub

    cmp = vbTextCompare
    If choice = vbYes Then cmp = vbBinaryCompare

    Set ur = ws.UsedRange
    last = ur.Row + ur.Rows.Count - 1

    startRow = ur.Row
    If startRow < 2 Then startRow = 2

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set rs = wb.Worksheets.Add( _
        After:=wb.Sheets(wb.Sheets.Count))
    rs.Name = "result filter"

    rs.Range("A1").Value2 = "No."
    rs.Range("B1").Value2 = "Address"
    rs.Range("C1").Value2 = "Content"
    outRow = 2

    For col = 1 To UBound(selected)
        If selected(col) Then
            r = startRow
            colName = Split(ws.Cells(1, col).Address, "$")(1)

            Do While r <= last
                first = r
                e = r + BLOCK_ROWS - 1
                If e > last Then e = last

                Set rg = ws.Cells(r, col).Resize(e - r + 1, 1)

                m = rg.MergeCells
                If IsNull(m) Then m = True

                If Not m Then a = rg.Value2

                Do While r <= e
                    If m Then
                        Set ma = ws.Cells(r, col).MergeArea

                        If prevCol < ma.Column Then
                            v = ma.Cells(1, 1).Value2
                        Else
                            v = Empty
                        End If

                        nextRow = ma.Row + ma.Rows.Count
                    Else
                        If IsArray(a) Then
                            v = a(r - first + 1, 1)
                        Else
                            v = a
                        End If
                        nextRow = r + 1
                    End If

                    If MatchKeyword(v, key, mode, cmp) Then
                        If m Then
                            adr = ma.Address(0, 0)
                        Else
                            adr = colName & r
                        End If

                        s = CStr(v)

                        If mode = 4 Then
                            s = Replace(s, vbLf, " ")
                            s = Replace(s, vbCr, " ")
                            s = Replace(s, vbTab, " ")
                            s = Replace(s, ChrW(12288), " ")
                        End If

                        p = 1

                        Do
                            If mode = 4 Then
                                p = InStr(p, s, key, cmp)
                                If p = 0 Then Exit Do

                                q = InStr(p, s, " ", vbBinaryCompare)
                                If q = 0 Then q = Len(s) + 1
                            Else
                                q = Len(s) + 1
                            End If

                            n = n + 1
                            buf(n, 1) = outRow + n - 2
                            buf(n, 2) = adr
                            buf(n, 3) = Mid$(s, p, q - p)

                            If n = BLOCK_ROWS Then
                                WriteResults rs, buf, n, outRow
                            End If

                            If mode <> 4 Then Exit Do
                            p = q + 1
                        Loop While p <= Len(s)
                    End If

                    r = nextRow
                Loop

                If IsArray(a) Then Erase a
            Loop

            prevCol = col
        End If
    Next col

    WriteResults rs, buf, n, outRow

    With rs
        .Range("A1:C1").Font.Bold = True
        .Columns("A").ColumnWidth = 8
        .Columns("B").ColumnWidth = 22
        .Columns("C").ColumnWidth = 80
    End With

    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen

    MsgBox outRow - 2 & " result(s) found."
    Exit Sub

Failed:
    msg = Err.Description

    On Error Resume Next
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen

    If Not rs Is Nothing Then
        msg = msg & vbCrLf & "Result sheete may be incomplete"
    End If

    MsgBox msg, vbExclamation
End Sub

Private Function MatchKeyword(ByVal v As Variant, _
    ByVal key As String, ByVal mode As Long, _
    ByVal cmp As VbCompareMethod) As Boolean

    Dim s As String, p As Long

    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function

    s = CStr(v)
    If Len(s) = 0 Then Exit Function

    Select Case mode
        Case 1
            p = InStr(1, s, key, cmp)

            Do While p > 0
                If p = 1 Then
                    MatchKeyword = True
                    Exit Function
                End If

                If Not IsCodeChar(Mid$(s, p - 1, 1)) Then
                    MatchKeyword = True
                    Exit Function
                End If

                p = InStr(p + 1, s, key, cmp)
            Loop

        Case 2, 4
            MatchKeyword = InStr(1, s, key, cmp) > 0

        Case 3
            MatchKeyword = StrComp(s, key, cmp) = 0
    End Select
End Function

Private Function IsCodeChar(ByVal s As String) As Boolean
    Select Case AscW(s)
        Case 48 To 57, 65 To 90, 95, 97 To 122
            IsCodeChar = True
    End Select
End Function

Private Sub WriteResults(ByVal rs As Worksheet, _
    ByRef buf() As Variant, ByRef n As Long, _
    ByRef outRow As Long)

    Dim a() As Variant, i As Long, j As Long

    If n = 0 Then Exit Sub

    If outRow + n - 1 > rs.Rows.Count Then
        Err.Raise vbObjectError + 501, , "Result exceeds row limit"
    End If

    With rs.Cells(outRow, 1).Resize(n, 3)
        .Columns(2).Resize(n, 2).NumberFormat = "@"

        If n = BLOCK_ROWS Then
            .Value2 = buf
        Else
            ReDim a(1 To n, 1 To 3)

            For i = 1 To n
                For j = 1 To 3
                    a(i, j) = buf(i, j)
                Next j
            Next i

            .Value2 = a
        End If
    End With

    outRow = outRow + n
    n = 0
End Sub
