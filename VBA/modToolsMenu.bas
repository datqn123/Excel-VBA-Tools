Option Explicit

Private hiddenRows As Collection
Public Const FILTER_TAG As String = "=731905=731905"
Private Const BATCH_TARGET_CELLS As Long = 50000
Private Const MAX_SELECTION_CELLS As Long = 1000000
Private Const ADDR_BUFFER_LIMIT As Long = 230
Private Const FLUSH_THRESHOLD As Long = 200

Public Function PromptText(prompt As String, title As String) As String
    Dim k As Variant
    k = Application.InputBox(prompt, title, Type:=2)
    If VarType(k) = vbBoolean Then Exit Function
    If Len(k) = 0 Then Exit Function
    If Len(k) > 255 Then
        MsgBox "Input too long"
        Exit Function
    End If
    PromptText = CStr(k)
End Function

Sub ShowTools()
    Dim m As CommandBar

    On Error Resume Next
    Application.CommandBars("QuickTools").Delete
    On Error GoTo Failed

    Set m = Application.CommandBars.Add( _
        "QuickTools", msoBarPopup, , True)

    With m.Controls.Add(msoControlPopup)
        .Caption = "&1. CheckRow"
        With .Controls.Add(msoControlButton)
            .Caption = "&1. Selected Range"
            .OnAction = "'" & ThisWorkbook.Name & "'!CheckRow"
        End With

        With .Controls.Add(msoControlButton)
            .Caption = "&2. Entire Workbook"
            .OnAction = "'" & ThisWorkbook.Name & "'!CheckRowAll"
        End With
    End With
    With m.Controls.Add(msoControlButton)
        .Caption = "&2. Filter by Text"
        .OnAction = "'" & ThisWorkbook.Name & "'!FilterByText"
    End With
    With m.Controls.Add(msoControlButton)
        .Caption = "&3. Quick Navigator"
        .OnAction = "'" & ThisWorkbook.Name & "'!NavToggle"
    End With
    With m.Controls.Add(msoControlButton)
        .Caption = "&4. Read Cell From All Sheets"
        .OnAction = "'" & ThisWorkbook.Name & "'!ReadCellFromAllSheet"
    End With
    With m.Controls.Add(msoControlButton)
        .Caption = "&5. Filter by Keyword"
        .OnAction = "'" & ThisWorkbook.Name & "'!FilterByKeyword"
    End With
    m.ShowPopup
    Exit Sub
Failed:
    MsgBox "Fail to create tools menu: " & Err.Description, vbExclamation
End Sub

Sub CheckSheet(ByVal ws As Worksheet, ByVal k As String)
    Dim f As Range
    Dim r1 As Long, r2 As Long
    Dim c1 As Long, c2 As Long

    With ws.Cells
        Set f = .Find("*", .Cells(ws.Rows.Count, ws.Columns.Count), _
            xlFormulas, xlPart, xlByRows, xlNext, False, False, False)
        If f Is Nothing Then Exit Sub
        r1 = f.Row

        r2 = .Find("*", .Cells(1, 1), xlFormulas, xlPart, _
            xlByRows, xlPrevious, False, False, False).Row
        c1 = .Find("*", .Cells(ws.Rows.Count, ws.Columns.Count), _
            xlFormulas, xlPart, xlByColumns, xlNext, False, False, False).Column
        c2 = .Find("*", .Cells(1, 1), xlFormulas, xlPart, xlByColumns, xlPrevious, False, False, False).Column
    End With

    CheckRowCore ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)), k
End Sub

Sub CheckRowAll()
    Dim ws As Worksheet, wb As Workbook
    Dim k As Variant, n As Long
    Dim old As Boolean

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub

    k = PromptText("Enter text:", "Check Workbook")
    If Len(k) = "" Then Exit Sub

    old = Application.ScreenUpdating
    On Error GoTo Failed
    Application.ScreenUpdating = False

    For Each ws In wb.Worksheets
        If Not ws.ProtectContents Then
            CheckSheet ws, CStr(k)
            n = n + 1
        End If
    Next ws

    Application.ScreenUpdating = old
    MsgBox "Checked sheets: " & n & "/" & wb.Worksheets.Count
    Exit Sub
Failed:
    Application.ScreenUpdating = old
    MsgBox ws.Name & ": " & Err.Description
End Sub

Sub CheckRow()
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Areas.Count > 1 Then Exit Sub

    If Selection.CountLarge > MAX_SELECTION_CELLS Then
        MsgBox "Selection is too large"
        Exit Sub
    End If

    CheckRowCore Selection
End Sub

Private Sub CheckRowCore(ByVal rg As Range, Optional ByVal k As Variant)
    Dim a As Variant
    Dim singleMode As Boolean
    Dim i As Long, j As Long, n As Long
    Dim nr As Long, nc As Long, s As Long
    Dim old As Boolean
    Dim buf As String, adr As String
    Dim bs As Long, rr As Long
    Dim hasData As Boolean

    singleMode = IsMissing(k)

    If singleMode Then
        k = PromptText("Enter text:", "Check Row")
        If k = "" Then Exit Sub
    End If

    old = Application.ScreenUpdating
    On Error GoTo Failed
    Application.ScreenUpdating = False
    ClearHighlight rg.Worksheet, ROW_TAG

    nr = rg.Rows.Count
    nc = rg.Columns.Count
    bs = BATCH_TARGET_CELLS \ nc

    For i = 1 To nr + 1
        j = 0
        hasData = False

        If i <= nr Then
            rr = (i - 1) Mod bs + 1

            If rr = 1 Then
                If IsArray(a) Then Erase a
                a = rg.Cells(i, 1).Resize( _
                    Application.Min(bs, nr - i + 1), nc).Value2
                If Not IsArray(a) Then
                    ReDim a(1 To 1, 1 To 1)
                    a(1, 1) = rg.Cells(i, 1).Value2
                End If
            End If

            For j = 1 To nc
                If Not IsEmpty(a(rr, j)) Then hasData = True

                If Not IsError(a(rr, j)) Then
                    If InStr(1, CStr(a(rr, j)), _
                        k, vbTextCompare) > 0 Then Exit For
                End If
            Next j
        End If

        If j > nc And hasData Then
            n = n + 1
            If s = 0 Then s = i

        ElseIf s > 0 Then
            adr = rg.Rows(s).Resize(i - s).Address
            If Len(buf) + Len(adr) > ADDR_BUFFER_LIMIT Then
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
    If singleMode Then MsgBox "NG Rows: " & n & "/" & nr
    Exit Sub
Failed:
    Application.ScreenUpdating = old
    If Not singleMode Then Err.Raise Err.Number, , Err.Description
    MsgBox Err.Description

End Sub

Private Sub PaintRows(rg As Range, Optional ByVal tag As String = ROW_TAG)
    AddFormatCondition rg, tag, vbYellow
End Sub

Sub FilterByText()
    Dim c As Range, k As Variant

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set c = ActiveCell
    k = c.Value2
    If IsError(k) Then Exit Sub
    If Len(Trim$(CStr(k))) = 0 Then Exit Sub

    ApplyTextFilter c, CStr(k)
End Sub

Public Sub ApplyTextFilter(ByVal target As Range, ByVal k As String)
    Dim rg As Range, ws As Worksheet, vis As Range, part As Range
    Dim a As Variant, i As Long, j As Long, last As Long
    Dim s As Long, n As Long, keep As Boolean
    Dim oldCol As Long
    Dim buf As String, old As Boolean, msg As String
    Dim chunks As New Collection
    Dim ur As Range
    Dim firstHit As Long

    If target Is Nothing Then Exit Sub
    If Len(k) = 0 Then Exit Sub
    old = Application.ScreenUpdating
    On Error GoTo Failed
    Set ws = target.Worksheet
    If ws Is ActiveSheet Then oldCol = ActiveWindow.ScrollColumn
    Set ur = ws.UsedRange
    Set rg = ws.Cells(ur.Row, target.Column).Resize(ur.Rows.Count, 1)

    If rg.Rows.Count < 2 Then Exit Sub
    If rg.Rows.Count > BATCH_TARGET_CELLS Or rg.CountLarge > MAX_SELECTION_CELLS Then
        MsgBox "Used range is too large"
        Exit Sub
    End If
    If ws.ProtectContents Then
        MsgBox "Sheet is protected"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    RestoreFilteredRows ws

    a = rg.Value2

    For i = UBound(a, 1) To 1 Step -1
        If keep And IsEmpty(a(i, 1)) Then
            If Application.CountA(ur.Rows(i)) = 0 Then keep = False
        End If
        If Not IsError(a(i, 1)) Then
            If InStr(1, CStr(a(i, 1)), k, vbBinaryCompare) > 0 Then
                If Not ws.Rows(rg.Row + i - 1).Hidden Then
                    keep = True
                    firstHit = i
                    buf = buf & "," & ws.Cells(rg.Row + i - 1, 1).Resize(1, rg.Column).Address(0, 0)
                    If Len(buf) >= FLUSH_THRESHOLD Then
                        PaintRows ws.Range(Mid$(buf, 2)), FILTER_TAG
                        buf = ""
                    End If
                End If
            End If
        End If
        a(i, 1) = keep
    Next i

    If Len(buf) > 0 Then PaintRows ws.Range(Mid$(buf, 2)), FILTER_TAG
    buf = ""

    For j = 1 To ws.Columns.Count
        If Not ws.Columns(j).Hidden Then Exit For
    Next j

    If j <= ws.Columns.Count Then
        On Error Resume Next
        Set vis = ws.Cells(rg.Row, j).Resize(rg.Rows.Count).SpecialCells(xlCellTypeVisible)
        On Error GoTo Failed
    End If
    If Not vis Is Nothing Then
        For Each part In vis.Areas
            last = part.Row - rg.Row + part.Rows.Count
            For i = part.Row - rg.Row + 1 To last + 1
                keep = True
                If i <= last Then
                    keep = a(i, 1)
                    If keep Then n = n + 1
                End If

                If Not keep Then
                    If s = 0 Then s = i
                ElseIf s > 0 Then
                    buf = buf & "," & (rg.Row + s - 1) & ":" & (rg.Row + i - 2)
                    s = 0
                    If Len(buf) >= FLUSH_THRESHOLD Then
                        chunks.Add ws.Range(Mid$(buf, 2))
                        buf = ""
                    End If
                End If
            Next i
        Next part
    End If

    If n > 0 Then
        If Len(buf) > 0 Then chunks.Add ws.Range(Mid$(buf, 2))
        If hiddenRows Is Nothing Then Set hiddenRows = New Collection
        For Each part In chunks
            hiddenRows.Add part
            part.EntireRow.Hidden = True
        Next part
        PaintRows rg, FILTER_TAG
    Else
        ClearHighlight ws, FILTER_TAG
    End If

    If n > 0 And firstHit > 0 Then
        FollowCell rg.Cells(firstHit, 1), oldCol
    End If
    Application.ScreenUpdating = old
    Exit Sub
Failed:
    msg = Err.Description
    On Error Resume Next
    Err.Clear
    If Not ws Is Nothing Then RestoreFilteredRows ws
    If Err.Number <> 0 Then msg = msg & vbCrLf & "Reset failed. Retry!"
    Application.ScreenUpdating = old
    MsgBox msg
End Sub

Public Sub RestoreFilteredRows(ws As Worksheet, Optional ByVal allTag As Boolean = False)
    Dim i As Long, rg As Range, owner As Worksheet

    If allTag Then
        ClearHighlight ws, ""
    Else
        ClearHighlight ws, FILTER_TAG
    End If

    If hiddenRows Is Nothing Then Exit Sub
    For i = hiddenRows.Count To 1 Step -1
        Set rg = Nothing
        Set owner = Nothing
        On Error Resume Next
        Set rg = hiddenRows(i)
        Set owner = rg.Parent
        On Error GoTo 0
        If owner Is Nothing Then
            hiddenRows.Remove i
        ElseIf owner Is ws Then
            rg.EntireRow.Hidden = False
            hiddenRows.Remove i
        End If
    Next i
    If hiddenRows.Count = 0 Then Set hiddenRows = Nothing

End Sub

Sub ReadCellFromAllSheet()
    Dim wb As Workbook, ws As Worksheet
    Dim rs As Worksheet, rg As Range
    Dim sh As Object
    Dim adr As String, v As String
    Dim a() As Variant, i As Long

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If wb.Worksheets.Count = 0 Then Exit Sub

    adr = PromptText("Cell address:", "read All Sheets")
    If adr = "" Then Exit Sub

    On Error Resume Next
    Set rg = wb.Worksheets(1).Range(adr)
    On Error GoTo Failed
    If rg Is Nothing Then
        MsgBox "Invalid cell"
        Exit Sub
    End If

    If rg.CountLarge <> 1 Then
        MsgBox "Enter only one cell"
        Exit Sub
    End If

    adr = rg.Address(0, 0)

    If wb.ProtectStructure Then
        MsgBox "Workbook is protected"
        Exit Sub
    End If

    For Each sh In wb.Sheets
        If LCase$(sh.Name) = "result" Then
            MsgBox "Result sheet already exists"
            Exit Sub
        End If
    Next sh

    ReDim a(1 To wb.Worksheets.Count + 1, 1 To 2)

    a(1, 1) = "Sheet Name"
    a(1, 2) = "Value (" & adr & ")"
    i = 1

    For Each ws In wb.Worksheets
        i = i + 1
        v = ws.Range(adr).Text
        If Len(Trim$(v)) = 0 Then v = "(blank)"

        a(i, 1) = ws.Name
        a(i, 2) = v
    Next ws

    Set rs = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    rs.Name = "result"

    With rs.Range("A1").Resize(i, 2)
        .NumberFormat = "@"
        .Value2 = a
        .Rows(1).Font.Bold = True
        .Columns.AutoFit
    End With

    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub
