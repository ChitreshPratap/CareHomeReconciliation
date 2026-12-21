Attribute VB_Name = "modCareHomeWriter"
Option Explicit

'===============================================================================
' Care Home - worksheet writer
'-------------------------------------------------------------------------------
' Takes the records LoadRows produced and puts them on a worksheet starting at
' A1. Presentation only: no parsing, no matching, no business rules here.
'
' Requires modCareHomeDateMatch (for LoadSourceRows, TLoadResult and TRow).
'
' Quick start - just run this from Alt+F8:
'     DumpLoadedRows
'
' Or call it with arguments:
'     WriteLoadedRows                               ' default sheet, default source
'     WriteLoadedRows Sheets("Audit")               ' a sheet of your choosing
'     WriteLoadedRows Sheets("Audit"), Sheets("Jan")        ' and a source sheet
'     WriteLoadedRows Sheets("Audit"), myArray, "A1", False ' keep what's there
'
' The function returns the number of data rows written.
'===============================================================================

Private Const DUMP_SHEET As String = "Loaded Rows"

' Columns in the dump, in order
Private Const C_SRCROW   As Long = 1
Private Const C_TDATE    As Long = 2
Private Const C_AC       As Long = 3
Private Const C_REF      As Long = 4
Private Const C_TYPE     As Long = 5
Private Const C_EXTREF   As Long = 6
Private Const C_DESC1    As Long = 7
Private Const C_DESC2    As Long = 8
Private Const C_UNIT     As Long = 9
Private Const C_QTY      As Long = 10
Private Const C_AMT      As Long = 11
Private Const C_SIGN     As Long = 12
Private Const C_FROM     As Long = 13
Private Const C_TO       As Long = 14
Private Const C_DAYS     As Long = 15
Private Const C_OK       As Long = 16
Private Const C_MDAYS    As Long = 17
Private Const C_ODAYS    As Long = 18
Private Const C_NOTE     As Long = 19
Private Const N_COLS     As Long = 19


'===============================================================================
' One-click entry point: loads from the default source and dumps to the default
' sheet at A1.
'===============================================================================
Public Sub DumpLoadedRows()
    Dim n As Long
    n = WriteLoadedRows()
    If n < 0 Then Exit Sub                  ' WriteLoadedRows already reported it
    MsgBox Format$(n, "#,##0") & " row(s) written to '" & DUMP_SHEET & "' at A1." & _
           vbCrLf & vbCrLf & _
           "Matched Days and Open Days are zero here - loading does not match.", _
           vbInformation, "Care Home - loaded rows"
End Sub


'===============================================================================
' Writes the LoadRows records to a sheet. Returns the count of data rows.
'
'   Target      - sheet to write to. Omitted: uses/creates "Loaded Rows".
'   Source      - passed straight through to LoadSourceRows. Omitted: the
'                 matcher module's default sheet. May be a Worksheet, a Range
'                 or a 2-D array.
'   TopLeftCell - where the header goes. Defaults to A1.
'   ClearFirst  - wipe the target sheet before writing. Default True.
'===============================================================================
Public Function WriteLoadedRows(Optional ByVal Target As Worksheet = Nothing, _
                                Optional ByVal Source As Variant = Empty, _
                                Optional ByVal TopLeftCell As String = "A1", _
                                Optional ByVal ClearFirst As Boolean = True) As Long

    Dim ld As TLoadResult
    Dim arr As Variant
    Dim ws As Worksheet
    Dim topLeft As Range, block As Range
    Dim scrn As Boolean, calc As XlCalculation

    scrn = Application.ScreenUpdating
    calc = Application.Calculation

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ld = LoadSourceRows(Source)
    arr = LoadedRowsToArray(ld)

    Set ws = ResolveTarget(Target)
    Set topLeft = ws.Range(TopLeftCell).Cells(1, 1)

    If ClearFirst Then ws.Cells.Clear       ' Clear removes contents and formats

    ' These two hold text that Excel would happily turn into dates
    ' ("01/02/2026"), so make the columns Text before anything lands in them.
    topLeft.Offset(0, C_TDATE - 1).Resize(UBound(arr, 1), 1).NumberFormat = "@"
    topLeft.Offset(0, C_DESC2 - 1).Resize(UBound(arr, 1), 1).NumberFormat = "@"

    Set block = topLeft.Resize(UBound(arr, 1), UBound(arr, 2))
    block.Value = arr                       ' the whole thing in one assignment

    FormatBlock ws, topLeft, block, ld.Count

    WriteLoadedRows = ld.Count

Tidy:
    Application.Calculation = calc
    Application.ScreenUpdating = scrn
    Exit Function

Fail:
    Application.Calculation = calc
    Application.ScreenUpdating = scrn
    WriteLoadedRows = -1                    ' caller can tell this apart from 0
    MsgBox "Could not write the loaded rows." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbCritical, "Care Home - loaded rows"
End Function


'===============================================================================
' Flattens TLoadResult into a 1-based 2-D Variant array, header in row 1.
' Exposed separately so you can take the array without touching a sheet.
'===============================================================================
Public Function LoadedRowsToArray(ByRef ld As TLoadResult, _
                                  Optional ByVal includeHeader As Boolean = True) As Variant

    Dim out() As Variant
    Dim i As Long, r As Long, base As Long

    base = IIf(includeHeader, 1, 0)

    If ld.Count = 0 Then                    ' Rows is unallocated - do not touch it
        If Not includeHeader Then
            LoadedRowsToArray = Empty
            Exit Function
        End If
        ReDim out(1 To 1, 1 To N_COLS)
        FillHeader out
        LoadedRowsToArray = out
        Exit Function
    End If

    ReDim out(1 To ld.Count + base, 1 To N_COLS)
    If includeHeader Then FillHeader out

    r = base
    For i = 1 To ld.Count
        r = r + 1
        With ld.Rows(i)
            out(r, C_SRCROW) = .SrcRow
            out(r, C_TDATE) = .TransDate
            out(r, C_AC) = .AC
            out(r, C_REF) = .Ref
            out(r, C_TYPE) = .TType
            out(r, C_EXTREF) = .ExtRef
            out(r, C_DESC1) = .Desc1
            out(r, C_DESC2) = .Desc2
            out(r, C_UNIT) = .UnitAmt
            out(r, C_QTY) = .qty
            out(r, C_AMT) = .Amt
            out(r, C_SIGN) = .Sgn
            If .IsOK Then
                out(r, C_FROM) = .dFrom
                out(r, C_TO) = .dTo
                out(r, C_DAYS) = DateDiff("d", .dFrom, .dTo) + 1
            End If
            out(r, C_OK) = .IsOK
            out(r, C_MDAYS) = .MatchedDays
            out(r, C_ODAYS) = .OpenDays
            out(r, C_NOTE) = .note
        End With
    Next i

    LoadedRowsToArray = out
End Function


'-------------------------------------------------------------------------------
Private Sub FillHeader(ByRef out() As Variant)
    out(1, C_SRCROW) = "Source Row"
    out(1, C_TDATE) = "Date"
    out(1, C_AC) = "AC Code"
    out(1, C_REF) = "Reference Code"
    out(1, C_TYPE) = "Trans Type"
    out(1, C_EXTREF) = "External Reference"
    out(1, C_DESC1) = "Trans Description1"
    out(1, C_DESC2) = "Trans Description2"
    out(1, C_UNIT) = "Unit Amount"
    out(1, C_QTY) = "Quantity"
    out(1, C_AMT) = "Amount"
    out(1, C_SIGN) = "Sign"
    out(1, C_FROM) = "From Date"
    out(1, C_TO) = "To Date"
    out(1, C_DAYS) = "Days In Period"
    out(1, C_OK) = "Parsed OK"
    out(1, C_MDAYS) = "Matched Days"
    out(1, C_ODAYS) = "Open Days"
    out(1, C_NOTE) = "Parse Note"
End Sub


'-------------------------------------------------------------------------------
Private Function ResolveTarget(ByVal Target As Worksheet) As Worksheet
    Dim ws As Worksheet

    If Not Target Is Nothing Then
        Set ResolveTarget = Target
        Exit Function
    End If

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DUMP_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
                 After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = DUMP_SHEET
    End If

    Set ResolveTarget = ws
End Function


'-------------------------------------------------------------------------------
Private Sub FormatBlock(ByVal ws As Worksheet, ByVal topLeft As Range, _
                        ByVal block As Range, ByVal nData As Long)

    Dim hdr As Range, body As Range
    Dim i As Long
    Dim v As Variant                        ' For Each needs a Variant, not a Long

    Set hdr = topLeft.Resize(1, N_COLS)
    With hdr
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With

    If nData > 0 Then
        Set body = topLeft.Offset(1, 0).Resize(nData, N_COLS)

        body.Columns(C_FROM).NumberFormat = "dd/mm/yyyy"
        body.Columns(C_TO).NumberFormat = "dd/mm/yyyy"
        body.Columns(C_UNIT).NumberFormat = "#,##0.00"
        body.Columns(C_AMT).NumberFormat = "#,##0.00;[Red]-#,##0.00"

        For Each v In Array(C_SRCROW, C_QTY, C_SIGN, C_DAYS, C_MDAYS, C_ODAYS)
            body.Columns(CLng(v)).HorizontalAlignment = xlCenter
        Next v

        ' flag anything the parser could not read, or flagged while reading
        ShadeProblems body
    End If

    With block.Borders
        .LineStyle = xlContinuous
        .Color = RGB(180, 180, 180)
        .Weight = xlThin
    End With

    block.Columns.AutoFit
    For i = 1 To N_COLS
        If block.Columns(i).ColumnWidth > 34 Then block.Columns(i).ColumnWidth = 34
    Next i
    hdr.RowHeight = 30

    FreezeHeader ws, topLeft
    ApplyFilter ws, block
End Sub


'-------------------------------------------------------------------------------
' Reads the block once into memory, then colours each category in a single
' operation. Touching the sheet row by row is what makes this kind of routine
' crawl on a large extract.
Private Sub ShadeProblems(ByVal body As Range)

    Dim v As Variant
    Dim r As Long, note As String
    Dim badRows As Range, oddRows As Range

    v = body.Value                          ' always 2-D: the block is 19 wide

    For r = 1 To UBound(v, 1)
        If v(r, C_OK) = False Then
            Set badRows = UnionWith(badRows, body.Rows(r))
        Else
            note = CStr(v(r, C_NOTE) & "")
            If InStr(1, note, "MISMATCH", vbTextCompare) > 0 _
               Or InStr(1, note, "<>", vbTextCompare) > 0 _
               Or InStr(1, note, "AMBIGUOUS", vbTextCompare) > 0 _
               Or InStr(1, note, "ZERO", vbTextCompare) > 0 Then
                Set oddRows = UnionWith(oddRows, body.Rows(r))
            End If
        End If
    Next r

    If Not badRows Is Nothing Then badRows.Interior.Color = RGB(255, 199, 206)
    If Not oddRows Is Nothing Then oddRows.Interior.Color = RGB(255, 235, 156)
End Sub


Private Function UnionWith(ByVal acc As Range, ByVal addition As Range) As Range
    If acc Is Nothing Then
        Set UnionWith = addition
    Else
        Set UnionWith = Application.Union(acc, addition)
    End If
End Function


'-------------------------------------------------------------------------------
' Freeze panes needs the sheet active, so put the selection back afterwards.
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


'-------------------------------------------------------------------------------
Private Sub ApplyFilter(ByVal ws As Worksheet, ByVal block As Range)
    On Error Resume Next
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    If block.Rows.Count > 1 Then block.AutoFilter
    On Error GoTo 0
End Sub

