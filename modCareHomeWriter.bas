Attribute VB_Name = "modCareHomeWriter"
Option Explicit

'===============================================================================
' Care Home - worksheet writer
'-------------------------------------------------------------------------------
' Presentation only: no parsing, no matching, no business rules.
'
' WriteArray is the whole engine. It formats by HEADER TEXT rather than by
' hard-coded column numbers, so one routine styles the matched, open, summary
' and loaded-rows outputs - and keeps working when a column is added or moved.
'
'   WriteArray m.MatchedArray, SheetFor("Matched Dates")
'===============================================================================

Private Const MONEY_FMT As String = "#,##0.00;[Red]-#,##0.00"
Private Const DATE_FMT  As String = "dd/mm/yyyy"
Private Const TEXT_FMT  As String = "@"

' A Const cannot call RGB(), hence the literals. Each is r + g*256 + b*65536.
Private Const CLR_HEADER As Long = 16247773     ' RGB(221, 235, 247)  pale blue
Private Const CLR_GOOD   As Long = 13561798     ' RGB(198, 239, 206)  green
Private Const CLR_WARN   As Long = 10284031     ' RGB(255, 235, 156)  amber
Private Const CLR_BAD    As Long = 13551615     ' RGB(255, 199, 206)  red


'===============================================================================
' Writes a 1-based 2-D array to a sheet. Returns the number of rows written.
'   arr         - as returned by the matcher; row 1 is expected to be a header
'   Target      - the sheet to write to
'   TopLeftCell - where the header goes
'   ClearFirst  - wipe the sheet before writing
'===============================================================================
Public Function WriteArray(ByVal arr As Variant, ByVal Target As Worksheet, _
                           Optional ByVal TopLeftCell As String = "A1", _
                           Optional ByVal ClearFirst As Boolean = True) As Long

    Dim topLeft As Range, block As Range, body As Range
    Dim nRows As Long, nCols As Long, c As Long
    Dim fmt As String
    Dim scrn As Boolean, calc As XlCalculation

    If IsEmpty(arr) Then Exit Function
    If Not IsArray(arr) Then Exit Function
    If Target Is Nothing Then Exit Function

    scrn = Application.ScreenUpdating
    calc = Application.Calculation

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    nRows = UBound(arr, 1)
    nCols = UBound(arr, 2)

    Set topLeft = Target.Range(TopLeftCell).Cells(1, 1)
    If ClearFirst Then Target.Cells.Clear
    Set block = topLeft.Resize(nRows, nCols)

    ' Text formats must be applied BEFORE the values land, or Excel converts
    ' things like "01/02/2026" in Trans Description2 into a date and silently
    ' re-reads it under US ordering.
    For c = 1 To nCols
        If ColumnFormat(CStr(arr(1, c))) = TEXT_FMT Then
            topLeft.Offset(0, c - 1).Resize(nRows, 1).NumberFormat = TEXT_FMT
        End If
    Next c

    block.Value = arr                            ' the whole thing in one go

    ' Number formats for everything else
    If nRows > 1 Then
        Set body = topLeft.Offset(1, 0).Resize(nRows - 1, nCols)
        For c = 1 To nCols
            fmt = ColumnFormat(CStr(arr(1, c)))
            If Len(fmt) > 0 And fmt <> TEXT_FMT Then
                body.Columns(c).NumberFormat = fmt
            End If
            If IsCentred(CStr(arr(1, c))) Then
                body.Columns(c).HorizontalAlignment = xlCenter
            End If
        Next c
        ShadeByStatus arr, topLeft, nRows, nCols
    End If

    StyleHeader topLeft.Resize(1, nCols)
    StyleBlock block, nCols
    FreezeHeader Target, topLeft
    ApplyFilter Target, block

    WriteArray = nRows

Tidy:
    Application.Calculation = calc
    Application.ScreenUpdating = scrn
    Exit Function

Fail:
    Application.Calculation = calc
    Application.ScreenUpdating = scrn
    WriteArray = -1
    MsgBox "Could not write to '" & Target.Name & "'." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbCritical, "Care Home writer"
End Function


'===============================================================================
' Convenience: write the three result sets to three sheets.
'===============================================================================
Public Sub WriteResults(ByVal m As clsCareHomeMatcher)
    If m Is Nothing Then Exit Sub
    WriteArray m.MatchedArray, SheetFor("Matched Dates")
    WriteArray m.OpenArray, SheetFor("Open Dates")
    WriteArray m.SummaryArray, SheetFor("Row Summary")
End Sub


'===============================================================================
' Finds a sheet by name in ThisWorkbook, creating it if it is not there.
'===============================================================================
Public Function SheetFor(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
                 After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    End If

    Set SheetFor = ws
End Function


'===============================================================================
' Flattens a TLoadResult into a 2-D array - the raw loader output, before any
' matching. Matched Days and Open Days are zero at that stage.
'===============================================================================
Public Function LoadedRowsToArray(ByRef ld As TLoadResult, _
                                  Optional ByVal IncludeHeader As Boolean = True) As Variant
    Dim hdr As Variant, out() As Variant
    Dim i As Long, r As Long, base As Long

    hdr = Array("Source Row", "Date", "AC Code", "Reference Code", "Trans Type", _
                "External Reference", "Trans Description1", "Trans Description2", _
                "Unit Amount", "Quantity", "Amount", "Sign", "From Date", "To Date", _
                "Days In Period", "Parsed OK", "Matched Days", "Open Days", "Parse Note")

    base = IIf(IncludeHeader, 1, 0)
    If ld.Count = 0 And Not IncludeHeader Then
        LoadedRowsToArray = Empty
        Exit Function
    End If

    ReDim out(1 To ld.Count + base, 1 To UBound(hdr) + 1)
    If IncludeHeader Then
        For i = 0 To UBound(hdr)
            out(1, i + 1) = hdr(i)
        Next i
    End If

    r = base
    For i = 1 To ld.Count
        r = r + 1
        With ld.Rows(i)
            out(r, 1) = .SrcRow
            out(r, 2) = .TransDate
            out(r, 3) = .AC
            out(r, 4) = .Ref
            out(r, 5) = .TType
            out(r, 6) = .ExtRef
            out(r, 7) = .Desc1
            out(r, 8) = .Desc2
            out(r, 9) = .UnitAmt
            out(r, 10) = .Qty
            out(r, 11) = .Amt
            out(r, 12) = .Sgn
            If .IsOK Then
                out(r, 13) = .DFrom
                out(r, 14) = .DTo
                out(r, 15) = DateDiff("d", .DFrom, .DTo) + 1
            End If
            out(r, 16) = .IsOK
            out(r, 17) = .MatchedDays
            out(r, 18) = .OpenDays
            out(r, 19) = .Note
        End With
    Next i

    LoadedRowsToArray = out
End Function


'===============================================================================
' Formatting decided by header text, not by column position
'===============================================================================
Private Function ColumnFormat(ByVal hdr As String) As String
    Dim h As String
    h = LCase$(Trim$(hdr))

    If h = "date" Then
        ColumnFormat = TEXT_FMT                  ' posting date, kept as loaded
    ElseIf InStr(h, "description2") > 0 Then
        ColumnFormat = TEXT_FMT                  ' "01/02/2026" must stay text
    ElseIf InStr(h, "date") > 0 Then
        ColumnFormat = DATE_FMT                  ' From Date, To Date
    ElseIf InStr(h, "amount") > 0 Then
        ColumnFormat = MONEY_FMT                 ' Unit Amount, Open Amount, ...
    End If
End Function


Private Function IsCentred(ByVal hdr As String) As Boolean
    Dim h As String
    h = LCase$(Trim$(hdr))
    IsCentred = (InStr(h, "days") > 0 _
              Or InStr(h, "row") > 0 _
              Or h = "quantity" Or h = "sign" Or h = "parsed ok")
End Function


'-------------------------------------------------------------------------------
' Colours the status cell where the data says something is wrong. Looks for a
' "Status" or "Parsed OK" column; does nothing when neither is present, which is
' why it is harmless on the matched and open sheets.
'-------------------------------------------------------------------------------
Private Sub ShadeByStatus(ByVal arr As Variant, ByVal topLeft As Range, _
                          ByVal nRows As Long, ByVal nCols As Long)

    Dim cStat As Long, cNote As Long
    Dim r As Long, clr As Long
    Dim good As Range, warn As Range, bad As Range
    Dim cell As Range

    cStat = FindColumn(arr, nCols, "Status")
    If cStat = 0 Then cStat = FindColumn(arr, nCols, "Parsed OK")
    If cStat = 0 Then Exit Sub
    cNote = FindColumn(arr, nCols, "Parse Note")

    For r = 2 To nRows
        clr = StatusColour(arr(r, cStat), IIf(cNote > 0, arr(r, cNote), ""))
        If clr <> 0 Then
            Set cell = topLeft.Offset(r - 1, cStat - 1)
            Select Case clr
                Case CLR_GOOD: Set good = UnionWith(good, cell)
                Case CLR_WARN: Set warn = UnionWith(warn, cell)
                Case CLR_BAD:  Set bad = UnionWith(bad, cell)
            End Select
        End If
    Next r

    If Not good Is Nothing Then good.Interior.Color = CLR_GOOD
    If Not warn Is Nothing Then warn.Interior.Color = CLR_WARN
    If Not bad Is Nothing Then bad.Interior.Color = CLR_BAD
End Sub


Private Function StatusColour(ByVal status As Variant, ByVal note As Variant) As Long
    Dim s As String, n As String

    If VarType(status) = vbBoolean Then
        If status = False Then
            StatusColour = CLR_BAD
            Exit Function
        End If
    Else
        s = LCase$(CStr(status & ""))
        If s = "fully matched" Then
            StatusColour = CLR_GOOD
            Exit Function
        ElseIf s = "partially matched" Then
            StatusColour = CLR_WARN
            Exit Function
        ElseIf Len(s) > 0 Then
            StatusColour = CLR_BAD
            Exit Function
        End If
    End If

    n = UCase$(CStr(note & ""))
    If InStr(n, "MISMATCH") > 0 Or InStr(n, "<>") > 0 _
       Or InStr(n, "AMBIGUOUS") > 0 Or InStr(n, "ZERO") > 0 Then
        StatusColour = CLR_WARN
    Else
        StatusColour = CLR_GOOD
    End If
End Function


Private Function FindColumn(ByVal arr As Variant, ByVal nCols As Long, _
                            ByVal hdr As String) As Long
    Dim c As Long
    For c = 1 To nCols
        If StrComp(Trim$(CStr(arr(1, c) & "")), hdr, vbTextCompare) = 0 Then
            FindColumn = c
            Exit Function
        End If
    Next c
End Function


Private Function UnionWith(ByVal acc As Range, ByVal addition As Range) As Range
    If acc Is Nothing Then
        Set UnionWith = addition
    Else
        Set UnionWith = Application.Union(acc, addition)
    End If
End Function


'===============================================================================
' Cosmetics
'===============================================================================
Private Sub StyleHeader(ByVal hdr As Range)
    With hdr
        .Font.Bold = True
        .Interior.Color = CLR_HEADER
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .RowHeight = 30
    End With
End Sub


Private Sub StyleBlock(ByVal block As Range, ByVal nCols As Long)
    Dim c As Long
    With block.Borders
        .LineStyle = xlContinuous
        .Color = RGB(180, 180, 180)
        .Weight = xlThin
    End With
    block.Columns.AutoFit
    For c = 1 To nCols
        If block.Columns(c).ColumnWidth > 34 Then block.Columns(c).ColumnWidth = 34
    Next c
End Sub


' FreezePanes needs the sheet active, so the previous selection is restored.
Private Sub FreezeHeader(ByVal ws As Worksheet, ByVal topLeft As Range)
    Dim prevSheet As Object, prevSel As Object

    On Error Resume Next
    Set prevSheet = ActiveSheet
    Set prevSel = Selection

    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Cells(topLeft.Row + 1, topLeft.Column).Select
    ActiveWindow.FreezePanes = True

    If Not prevSheet Is Nothing Then
        prevSheet.Activate
        If Not prevSel Is Nothing Then prevSel.Select
    End If
    On Error GoTo 0
End Sub


Private Sub ApplyFilter(ByVal ws As Worksheet, ByVal block As Range)
    On Error Resume Next
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    If block.Rows.Count > 1 Then block.AutoFilter
    On Error GoTo 0
End Sub
