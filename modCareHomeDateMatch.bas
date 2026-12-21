Attribute VB_Name = "modCareHomeDateMatch"

Option Explicit

'===============================================================================
' Care Home - service-period offset matcher
'-------------------------------------------------------------------------------
' Nothing here writes to a worksheet. Every public routine hands back a 1-based
' two-dimensional Variant array; modCareHomeWriter puts those on sheets.
'
' PUBLIC API - grouped into date ranges
'   GetMatchedDates(...)        date ranges that have an offsetting entry
'   GetOpenDates(...)           date ranges left without an offset
'   GetRowSummary(...)          one row per source row
'   GetCareHomeResults(...)     all three in one pass
'
' PUBLIC API - one row per individual date, nothing grouped
'   GetCareHomeResultsPerDate(...)   same three, per date
'   BuildMatchedArrayPerDate(...)    same arguments as BuildMatchedArray
'   BuildOpenArrayPerDate(...)       same arguments as BuildOpenArray
'   GetMatchedDays(...)              matched days for dates you pass, in full
'
' The grouped builders and the per-date builders are separate: neither changes
' the other. Grouped output is for reading, per-date output for drilling in.
'
' SOURCE argument (all routines, optional)
'   omitted / Empty .. reads worksheet SRC_SHEET of ThisWorkbook
'   a Worksheet   .... reads columns A:J of that sheet
'   a Range ......... uses that range's .Value
'   a 2-D array ..... used as supplied
'   The array is expected to start at sheet row 1 (header), so the "Source Row"
'   column in the results lines up with the real worksheet row numbers.
'
' PERIOD RULES
'   "16/01/2026 - 31/01/2026", Qty 16 -> 16 Jan .. 31 Jan   (range as written)
'   01/02/2026,                Qty 28 -> 01 Feb .. 28 Feb   (start + Qty - 1)
'   15/07/2026,                Qty  1 -> 15 Jul only        (start + Qty - 1)
'
' Rows are expanded to individual service days before matching, so partial
' overlaps resolve correctly: +23/07-31/07 (9d) against -23/07-30/07 (8d)
' matches 8 days and leaves 31/07 open.
'
' The sign of a row comes ONLY from the Amount column. Trans Type is never used
' for it - the data carries negative Invoices and positive Receipts.
'===============================================================================

'------------------------------ CONFIG -----------------------------------------
Private Const SRC_SHEET      As String = "Sheet1"   ' default source sheet
Private Const FIRST_DATA_ROW As Long = 2            ' first row below the header

Private Const COL_DATE   As Long = 1                ' A  Date
Private Const COL_AC     As Long = 2                ' B  AC Code
Private Const COL_REF    As Long = 3                ' C  Reference Code
Private Const COL_TYPE   As Long = 4                ' D  Trans Type
Private Const COL_EXTREF As Long = 5                ' E  External Reference
Private Const COL_DESC1  As Long = 6                ' F  Trans Description1
Private Const COL_DESC2  As Long = 7                ' G  Trans Description2
Private Const COL_UNIT   As Long = 8                ' H  Unit Amount
Private Const COL_QTY    As Long = 9                ' I  Quantity
Private Const COL_AMT    As Long = 10               ' J  Amount

' ---- What has to agree before two days can offset each other -----------------
' Service date and Unit Amount always have to agree. Everything below is an
' additional restriction you can switch on or off independently.
Private Const MATCH_SAME_AC_CODE    As Boolean = False ' B  AC Code
Private Const MATCH_SAME_TRANS_DATE As Boolean = False ' A  Date (posting date)
Private Const MATCH_SAME_AMOUNT     As Boolean = False ' J  Amount, absolute value
Private Const MATCH_SAME_DESC1      As Boolean = False ' F  Trans Description1
Private Const MATCH_SAME_REF_CODE   As Boolean = False ' C  Reference Code
Private Const MATCH_SAME_EXT_REF    As Boolean = False ' E  External Reference

' Text periods are read day-first, so 16/01/2026 is 16 January
Private Const DAY_FIRST As Boolean = True

Private Const SEP As String = "|"
'-------------------------------------------------------------------------------

Private rx As Object


'===============================================================================
' PUBLIC API - grouped
'===============================================================================

' Every date range that has an offsetting opposite-sign entry agreeing on Unit
' Amount (plus whatever else is switched on above).
'
' Columns: Unit Amount | From Date | To Date | Days | Matched Amount (+) |
'          Matched Amount (-) | Positive Row | Positive AC Code |
'          Positive Ref | Positive Desc | Negative Row | Negative AC Code |
'          Negative Ref | Negative Desc
'
' Returns Empty when there is nothing to report and includeHeader is False.
Public Function GetMatchedDates(Optional ByVal Source As Variant = Empty, _
                                Optional ByVal includeHeader As Boolean = True) As Variant
    Dim m As Variant, o As Variant, s As Variant
    GetCareHomeResults m, o, s, Source, includeHeader
    GetMatchedDates = m
End Function


' Date ranges left without an offset.
' Columns: Unit Amount | From Date | To Date | Days | Open Amount | Source Row |
'          AC Code | Reference Code | Trans Type | Trans Description1 |
'          Trans Description2 | Why Open
Public Function GetOpenDates(Optional ByVal Source As Variant = Empty, _
                             Optional ByVal includeHeader As Boolean = True) As Variant
    Dim m As Variant, o As Variant, s As Variant
    GetCareHomeResults m, o, s, Source, includeHeader
    GetOpenDates = o
End Function


' One row per source row.
' Columns: Source Row | Date | AC Code | Reference Code | Trans Type |
'          Trans Description1 | Trans Description2 | Unit Amount | Quantity |
'          Amount | From Date | To Date | Days In Period | Matched Days |
'          Matched Amount | Open Days | Open Amount | Status | Parse Note
Public Function GetRowSummary(Optional ByVal Source As Variant = Empty, _
                              Optional ByVal includeHeader As Boolean = True) As Variant
    Dim m As Variant, o As Variant, s As Variant
    GetCareHomeResults m, o, s, Source, includeHeader
    GetRowSummary = s
End Function


'-------------------------------------------------------------------------------
' All three results in a single pass. Use this when you want more than one of
' them - the three wrappers above each run the match from scratch.
'-------------------------------------------------------------------------------
Public Sub GetCareHomeResults(ByRef matchedDates As Variant, _
                              ByRef openDates As Variant, _
                              ByRef rowSummary As Variant, _
                              Optional ByVal Source As Variant = Empty, _
                              Optional ByVal includeHeader As Boolean = True)

    Dim src As Variant
    Dim ld As TLoadResult
    Dim mt() As TDay, nMt As Long
    Dim op() As TDay, nOp As Long

    src = SourceToArray(Source)
    ld = LoadRows(src)

    If ld.Count = 0 Then
        matchedDates = EmptyResult(MatchedHeader(), includeHeader)
        openDates = EmptyResult(OpenHeader(), includeHeader)
        rowSummary = EmptyResult(SummaryHeader(), includeHeader)
        Exit Sub
    End If

    RunMatch ld.Rows, ld.Count, mt, nMt, op, nOp

    matchedDates = BuildMatchedArray(mt, nMt, ld.Rows, includeHeader)
    openDates = BuildOpenArray(op, nOp, ld.Rows, includeHeader)
    rowSummary = BuildSummaryArray(ld.Rows, ld.Count, includeHeader)
End Sub


'===============================================================================
' PUBLIC API - per date
'===============================================================================

'-------------------------------------------------------------------------------
' The same thing GetCareHomeResults does, but with the per-date builders, so no
' date range is ever formed. GetCareHomeResults itself is untouched: call either
' and compare.
'
'   Dim mArr As Variant, oArr As Variant, sArr As Variant
'   GetCareHomeResultsPerDate mArr, oArr, sArr
'-------------------------------------------------------------------------------
Public Sub GetCareHomeResultsPerDate(ByRef matchedDates As Variant, _
                                     ByRef openDates As Variant, _
                                     ByRef rowSummary As Variant, _
                                     Optional ByVal Source As Variant = Empty, _
                                     Optional ByVal includeHeader As Boolean = True)

    Dim src As Variant
    Dim ld As TLoadResult
    Dim mt() As TDay, nMt As Long
    Dim op() As TDay, nOp As Long

    src = SourceToArray(Source)
    ld = LoadRows(src)

    If ld.Count = 0 Then
        matchedDates = EmptyResult(MatchedPerDateHeader(), includeHeader)
        openDates = EmptyResult(OpenPerDateHeader(), includeHeader)
        rowSummary = EmptyResult(SummaryHeader(), includeHeader)
        Exit Sub
    End If

    RunMatch ld.Rows, ld.Count, mt, nMt, op, nOp

    matchedDates = BuildMatchedArrayPerDate(mt, nMt, ld.Rows, includeHeader)
    openDates = BuildOpenArrayPerDate(op, nOp, ld.Rows, includeHeader)
    rowSummary = BuildSummaryArray(ld.Rows, ld.Count, includeHeader)
End Sub


'-------------------------------------------------------------------------------
' Resolves Source the usual way and returns the parsed row records plus their
' count. Matched Days and Open Days are still zero at this point - they are
' filled in by the matching stage, not by loading.
'-------------------------------------------------------------------------------
Public Function LoadSourceRows(Optional ByVal Source As Variant = Empty) As TLoadResult
    LoadSourceRows = LoadRows(SourceToArray(Source))
End Function


'-------------------------------------------------------------------------------
' What currently has to agree, in plain English. Useful for logging.
'-------------------------------------------------------------------------------
Public Function CriteriaText() As String
    Dim s As String
    s = "Service date + Unit Amount"
    If MATCH_SAME_AC_CODE Then s = s & " + AC Code"
    If MATCH_SAME_TRANS_DATE Then s = s & " + Date"
    If MATCH_SAME_AMOUNT Then s = s & " + Amount"
    If MATCH_SAME_DESC1 Then s = s & " + Trans Description1"
    If MATCH_SAME_REF_CODE Then s = s & " + Reference Code"
    If MATCH_SAME_EXT_REF Then s = s & " + External Reference"
    CriteriaText = s
End Function


'===============================================================================
' Source handling
'===============================================================================
Private Function SourceToArray(ByVal Source As Variant) As Variant

    Dim ws As Worksheet, lastRow As Long

    If IsEmpty(Source) Then
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(SRC_SHEET)
        On Error GoTo 0
        If ws Is Nothing Then
            Err.Raise vbObjectError + 513, "SourceToArray", _
                      "Sheet '" & SRC_SHEET & "' not found. Pass a Worksheet, a Range " & _
                      "or an array instead, or change SRC_SHEET."
        End If
    ElseIf TypeName(Source) = "Worksheet" Then
        Set ws = Source
    ElseIf TypeName(Source) = "Range" Then
        SourceToArray = RangeToArray(Source)
        Exit Function
    ElseIf IsArray(Source) Then
        If DimCount(Source) <> 2 Then
            Err.Raise vbObjectError + 514, "SourceToArray", _
                      "Source array must be two-dimensional (as returned by Range.Value)."
        End If
        SourceToArray = Source
        Exit Function
    Else
        Err.Raise vbObjectError + 515, "SourceToArray", _
                  "Source must be a Worksheet, a Range, a 2-D array, or omitted."
    End If

    ' Probe up a column that is reliably populated. External Reference is blank
    ' in every row of this extract, so probing it would find nothing.
    lastRow = ws.Cells(ws.Rows.Count, COL_AC).End(xlUp).Row
    If lastRow < FIRST_DATA_ROW Then
        SourceToArray = Empty
        Exit Function
    End If

    SourceToArray = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, COL_AMT)).Value
End Function


Private Function RangeToArray(ByVal rng As Range) As Variant
    Dim v As Variant, a() As Variant
    v = rng.Value
    If Not IsArray(v) Then                   ' single cell
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = v
        RangeToArray = a
    Else
        RangeToArray = v
    End If
End Function


' How many dimensions an array has. The only way to ask in VBA is to probe.
Private Function DimCount(ByVal a As Variant) As Long
    Dim i As Long, t As Long
    On Error GoTo Done
    For i = 1 To 60
        t = LBound(a, i)
        DimCount = i
    Next i
Done:
    On Error GoTo 0
End Function


'===============================================================================
' Read rows out of the source array
'-------------------------------------------------------------------------------
' Takes the source array and nothing else. Returns both the records and the
' count in one value - see TLoadResult.
'===============================================================================
Private Function LoadRows(ByVal src As Variant) As TLoadResult

    Dim res As TLoadResult
    Dim i As Long, n As Long
    Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long, rStart As Long

    res.Count = 0

    If IsEmpty(src) Then GoTo Finish
    If Not IsArray(src) Then GoTo Finish
    If DimCount(src) <> 2 Then
        Err.Raise vbObjectError + 517, "LoadRows", _
                  "Source array must be two-dimensional (as returned by Range.Value)."
    End If

    r1 = LBound(src, 1): r2 = UBound(src, 1)
    c1 = LBound(src, 2): c2 = UBound(src, 2)

    If c2 - c1 + 1 < COL_AMT Then
        Err.Raise vbObjectError + 516, "LoadRows", _
                  "Source needs at least " & COL_AMT & " columns (A:J); got " & _
                  (c2 - c1 + 1) & "."
    End If

    rStart = MaxL(r1, FIRST_DATA_ROW)
    If r2 < rStart Then GoTo Finish             ' header only, or empty

    ReDim res.Rows(1 To r2 - rStart + 1)        ' sized once to the maximum
    n = 0

    For i = rStart To r2
        ' Keep a row if EITHER key field has something: a row missing its AC
        ' Code is a data problem to report, not one to silently drop.
        If Len(Trim$(ValAsText(src(i, COL_AC)))) > 0 _
           Or Len(Trim$(ValAsText(src(i, COL_DESC2)))) > 0 Then

            n = n + 1
            With res.Rows(n)
                .SrcRow = i
                .TransDate = ValAsText(src(i, COL_DATE))
                .AC = Trim$(ValAsText(src(i, COL_AC)))
                .Ref = Trim$(ValAsText(src(i, COL_REF)))
                .TType = Trim$(ValAsText(src(i, COL_TYPE)))
                .ExtRef = Trim$(ValAsText(src(i, COL_EXTREF)))
                .Desc1 = Trim$(ValAsText(src(i, COL_DESC1)))
                .Desc2 = ValAsText(src(i, COL_DESC2))
                .UnitAmt = Nz(src(i, COL_UNIT))
                .qty = CLng(Nz(src(i, COL_QTY)))
                .Amt = Nz(src(i, COL_AMT))
                .Sgn = IIf(.Amt < 0, -1, 1)
                .IsOK = ParsePeriod(src(i, COL_DESC2), .qty, .dFrom, .dTo, .note)

                ' These annotate; they never reject a row.
                If .IsOK Then
                    If Abs(Abs(.Amt) - Abs(.UnitAmt * .qty)) > 0.005 Then
                        .note = Trim$(.note & " / AMOUNT <> UNIT x QTY")
                    End If
                    If .UnitAmt = 0 Then .note = Trim$(.note & " / UNIT AMOUNT IS ZERO")
                End If
            End With
        End If
    Next i

    ' trim the over-allocation so Count and UBound(Rows) agree
    If n = 0 Then
        Erase res.Rows
    ElseIf n < UBound(res.Rows) Then
        ReDim Preserve res.Rows(1 To n)
    End If
    res.Count = n

Finish:
    LoadRows = res
End Function


'===============================================================================
' Expand to days and pair them off
'===============================================================================
Public Sub RunMatch(ByRef rws() As TRow, ByVal nRows As Long, _
                    ByRef mt() As TDay, ByRef nMt As Long, _
                    ByRef op() As TDay, ByRef nOp As Long)

    Dim dPos As Object, dNeg As Object, dKeys As Object
    Dim i As Long, j As Long, dSer As Long
    Dim k As String, pfx As String
    Dim vK As Variant, cP As Collection, cN As Collection
    Dim nP As Long, nN As Long, nm As Long

    Set dPos = CreateObject("Scripting.Dictionary")
    Set dNeg = CreateObject("Scripting.Dictionary")
    Set dKeys = CreateObject("Scripting.Dictionary")

    ' --- explode: one entry per service day, holding only the row index
    For i = 1 To nRows
        If rws(i).IsOK And rws(i).UnitAmt <> 0 Then
            pfx = MatchPrefix(rws(i))
            For dSer = CLng(CDbl(rws(i).dFrom)) To CLng(CDbl(rws(i).dTo))
                k = pfx & SEP & CStr(dSer)
                If Not dKeys.Exists(k) Then dKeys.Add k, pfx
                If rws(i).Sgn > 0 Then
                    If Not dPos.Exists(k) Then dPos.Add k, New Collection
                    dPos(k).Add i
                Else
                    If Not dNeg.Exists(k) Then dNeg.Add k, New Collection
                    dNeg(k).Add i
                End If
            Next dSer
        End If
    Next i

    ReDim mt(1 To MaxL(dKeys.Count, 1))
    ReDim op(1 To MaxL(dKeys.Count, 1))
    nMt = 0: nOp = 0

    ' --- pair off: min(positives, negatives) match, the remainder is open
    For Each vK In dKeys.Keys
        k = CStr(vK)
        Set cP = Nothing: Set cN = Nothing
        If dPos.Exists(k) Then Set cP = dPos(k)
        If dNeg.Exists(k) Then Set cN = dNeg(k)
        nP = 0: If Not cP Is Nothing Then nP = cP.Count
        nN = 0: If Not cN Is Nothing Then nN = cN.Count
        nm = MinL(nP, nN)

        pfx = CStr(dKeys(k))
        dSer = CLng(Mid$(k, InStrRev(k, SEP) + 1))

        For j = 1 To nm                       ' paired days, FIFO within the date
            nMt = nMt + 1
            If nMt > UBound(mt) Then ReDim Preserve mt(1 To nMt * 2)
            With mt(nMt)
                .Prefix = pfx
                .Dt = dSer
                .RowA = cP(j)
                .RowB = cN(j)
                .UnitAmt = rws(.RowA).UnitAmt
            End With
            rws(cP(j)).MatchedDays = rws(cP(j)).MatchedDays + 1
            rws(cN(j)).MatchedDays = rws(cN(j)).MatchedDays + 1
        Next j

        For j = nm + 1 To nP                  ' leftover positive days
            nOp = nOp + 1
            If nOp > UBound(op) Then ReDim Preserve op(1 To nOp * 2)
            With op(nOp)
                .Prefix = pfx
                .Dt = dSer
                .RowA = cP(j)
                .Sgn = 1
                .UnitAmt = rws(.RowA).UnitAmt
            End With
            rws(cP(j)).OpenDays = rws(cP(j)).OpenDays + 1
        Next j

        For j = nm + 1 To nN                  ' leftover negative days
            nOp = nOp + 1
            If nOp > UBound(op) Then ReDim Preserve op(1 To nOp * 2)
            With op(nOp)
                .Prefix = pfx
                .Dt = dSer
                .RowA = cN(j)
                .Sgn = -1
                .UnitAmt = rws(.RowA).UnitAmt
            End With
            rws(cN(j)).OpenDays = rws(cN(j)).OpenDays + 1
        Next j
    Next vK
End Sub


'===============================================================================
' Headers
'-------------------------------------------------------------------------------
' The writer formats by header text, so these names matter. A header that is
' exactly "Date", or "Pos Date" / "Neg Date", is the POSTING date and is written
' as text, as loaded. Any other header containing "Date" is a real date and gets
' a date format. A header containing "Amount" gets a money format.
'===============================================================================
Public Function MatchedHeader() As Variant
    MatchedHeader = Array("Unit Amount", "From Date", "To Date", "Days", _
                          "Matched Amount (+)", "Matched Amount (-)", _
                          "Positive Row", "Positive AC Code", "Positive Ref", "Positive Desc", _
                          "Negative Row", "Negative AC Code", "Negative Ref", "Negative Desc")
End Function

Public Function OpenHeader() As Variant
    OpenHeader = Array("Unit Amount", "From Date", "To Date", "Days", _
                       "Open Amount", "Source Row", "AC Code", "Reference Code", _
                       "Trans Type", "Trans Description1", "Trans Description2", "Why Open")
End Function

Public Function SummaryHeader() As Variant
    SummaryHeader = Array("Source Row", "Date", "AC Code", "Reference Code", "Trans Type", _
                          "Trans Description1", "Trans Description2", "Unit Amount", _
                          "Quantity", "Amount", "From Date", "To Date", "Days In Period", _
                          "Matched Days", "Matched Amount", "Open Days", "Open Amount", _
                          "Status", "Parse Note")
End Function

Public Function MatchedPerDateHeader() As Variant
    MatchedPerDateHeader = Array("Unit Amount", "Service Date", _
                                 "Matched Amount (+)", "Matched Amount (-)", _
                                 "Positive Row", "Positive AC Code", _
                                 "Positive Ref", "Positive Desc", _
                                 "Negative Row", "Negative AC Code", _
                                 "Negative Ref", "Negative Desc")
End Function

Public Function OpenPerDateHeader() As Variant
    OpenPerDateHeader = Array("Unit Amount", "Service Date", "Open Amount", _
                              "Source Row", "AC Code", "Reference Code", _
                              "Trans Type", "Trans Description1", _
                              "Trans Description2", "Why Open")
End Function

Public Function MatchedDayHeader() As Variant
    MatchedDayHeader = Array( _
        "Service Date", "Unit Amount", "Day Amount (+)", "Day Amount (-)", _
        "Pos Row", "Pos Date", "Pos AC Code", "Pos Reference Code", _
        "Pos Trans Type", "Pos Trans Description1", "Pos Trans Description2", _
        "Pos Quantity", "Pos Amount", "Pos From Date", "Pos To Date", _
        "Neg Row", "Neg Date", "Neg AC Code", "Neg Reference Code", _
        "Neg Trans Type", "Neg Trans Description1", "Neg Trans Description2", _
        "Neg Quantity", "Neg Amount", "Neg From Date", "Neg To Date")
End Function


'===============================================================================
' Builders - GROUPED into date ranges
'===============================================================================
Public Function BuildMatchedArray(ByRef mt() As TDay, ByVal n As Long, _
                                  ByRef rws() As TRow, _
                                  ByVal includeHeader As Boolean) As Variant

    Dim out() As Variant, hdr As Variant
    Dim idx() As Long, ky() As String
    Dim i As Long, r As Long, gStart As Long, gEnd As Long, days As Long
    Dim nGrp As Long, base As Long

    hdr = MatchedHeader()
    If n = 0 Then
        BuildMatchedArray = EmptyResult(hdr, includeHeader)
        Exit Function
    End If

    ReDim idx(1 To n): ReDim ky(1 To n)
    For i = 1 To n
        idx(i) = i
        ky(i) = mt(i).Prefix & SEP & Format$(mt(i).RowA, "0000000") & SEP & _
                Format$(mt(i).RowB, "0000000") & SEP & Format$(mt(i).Dt, "0000000")
    Next i
    QuickSortIdx ky, idx, 1, n

    nGrp = CountGroups(mt, idx, n, True)
    base = IIf(includeHeader, 1, 0)
    ReDim out(1 To nGrp + base, 1 To UBound(hdr) - LBound(hdr) + 1)
    If includeHeader Then
        For i = LBound(hdr) To UBound(hdr)
            out(1, i - LBound(hdr) + 1) = hdr(i)
        Next i
    End If

    r = base
    i = 1
    Do While i <= n
        gStart = i
        gEnd = i
        Do While gEnd < n
            If mt(idx(gEnd + 1)).Prefix = mt(idx(gStart)).Prefix _
               And mt(idx(gEnd + 1)).RowA = mt(idx(gStart)).RowA _
               And mt(idx(gEnd + 1)).RowB = mt(idx(gStart)).RowB _
               And mt(idx(gEnd + 1)).Dt = mt(idx(gEnd)).Dt + 1 Then
                gEnd = gEnd + 1
            Else
                Exit Do
            End If
        Loop

        days = mt(idx(gEnd)).Dt - mt(idx(gStart)).Dt + 1
        r = r + 1
        out(r, 1) = mt(idx(gStart)).UnitAmt
        out(r, 2) = CDate(mt(idx(gStart)).Dt)
        out(r, 3) = CDate(mt(idx(gEnd)).Dt)
        out(r, 4) = days
        out(r, 5) = days * mt(idx(gStart)).UnitAmt
        out(r, 6) = -days * mt(idx(gStart)).UnitAmt
        With rws(mt(idx(gStart)).RowA)
            out(r, 7) = .SrcRow
            out(r, 8) = .AC
            out(r, 9) = .Ref
            out(r, 10) = .Desc1
        End With
        With rws(mt(idx(gStart)).RowB)
            out(r, 11) = .SrcRow
            out(r, 12) = .AC
            out(r, 13) = .Ref
            out(r, 14) = .Desc1
        End With

        i = gEnd + 1
    Loop

    BuildMatchedArray = out
End Function


'-------------------------------------------------------------------------------
Public Function BuildOpenArray(ByRef op() As TDay, ByVal n As Long, _
                               ByRef rws() As TRow, _
                               ByVal includeHeader As Boolean) As Variant

    Dim out() As Variant, hdr As Variant
    Dim idx() As Long, ky() As String
    Dim i As Long, r As Long, gStart As Long, gEnd As Long, days As Long
    Dim nGrp As Long, base As Long, why As String

    hdr = OpenHeader()
    If n = 0 Then
        BuildOpenArray = EmptyResult(hdr, includeHeader)
        Exit Function
    End If

    ReDim idx(1 To n)
    ReDim ky(1 To n)

    For i = 1 To n
        idx(i) = i
        ky(i) = OpenSortKey(op(i))
    Next i
    QuickSortIdx ky, idx, 1, n

    nGrp = CountGroups(op, idx, n, False)
    base = IIf(includeHeader, 1, 0)
    ReDim out(1 To nGrp + base, 1 To UBound(hdr) - LBound(hdr) + 1)
    If includeHeader Then
        For i = LBound(hdr) To UBound(hdr)
            out(1, i - LBound(hdr) + 1) = hdr(i)
        Next i
    End If

    why = "No opposite-sign day agreeing on: " & CriteriaText()

    r = base
    i = 1
    Do While i <= n
        gStart = i
        gEnd = i
        Do While gEnd < n
            If op(idx(gEnd + 1)).Prefix = op(idx(gStart)).Prefix _
               And op(idx(gEnd + 1)).RowA = op(idx(gStart)).RowA _
               And op(idx(gEnd + 1)).Sgn = op(idx(gStart)).Sgn _
               And op(idx(gEnd + 1)).Dt = op(idx(gEnd)).Dt + 1 Then
                gEnd = gEnd + 1
            Else
                Exit Do
            End If
        Loop

        days = op(idx(gEnd)).Dt - op(idx(gStart)).Dt + 1
        r = r + 1
        out(r, 1) = op(idx(gStart)).UnitAmt
        out(r, 2) = CDate(op(idx(gStart)).Dt)
        out(r, 3) = CDate(op(idx(gEnd)).Dt)
        out(r, 4) = days
        out(r, 5) = days * op(idx(gStart)).UnitAmt * op(idx(gStart)).Sgn
        With rws(op(idx(gStart)).RowA)
            out(r, 6) = .SrcRow
            out(r, 7) = .AC
            out(r, 8) = .Ref
            out(r, 9) = .TType
            out(r, 10) = .Desc1
            out(r, 11) = .Desc2
        End With
        out(r, 12) = why

        i = gEnd + 1
    Loop

    BuildOpenArray = out
End Function


'-------------------------------------------------------------------------------
Private Function BuildSummaryArray(ByRef rws() As TRow, ByVal n As Long, _
                                   ByVal includeHeader As Boolean) As Variant

    Dim out() As Variant, hdr As Variant
    Dim i As Long, r As Long, base As Long, st As String

    hdr = SummaryHeader()
    If n = 0 Then
        BuildSummaryArray = EmptyResult(hdr, includeHeader)
        Exit Function
    End If

    base = IIf(includeHeader, 1, 0)
    ReDim out(1 To n + base, 1 To UBound(hdr) - LBound(hdr) + 1)
    If includeHeader Then
        For i = LBound(hdr) To UBound(hdr)
            out(1, i - LBound(hdr) + 1) = hdr(i)
        Next i
    End If

    r = base
    For i = 1 To n
        r = r + 1
        With rws(i)
            out(r, 1) = .SrcRow
            out(r, 2) = .TransDate
            out(r, 3) = .AC
            out(r, 4) = .Ref
            out(r, 5) = .TType
            out(r, 6) = .Desc1
            out(r, 7) = .Desc2
            out(r, 8) = .UnitAmt
            out(r, 9) = .qty
            out(r, 10) = .Amt

            If .IsOK Then
                out(r, 11) = .dFrom
                out(r, 12) = .dTo
                out(r, 13) = DateDiff("d", .dFrom, .dTo) + 1
                out(r, 14) = .MatchedDays
                out(r, 15) = .MatchedDays * .UnitAmt * .Sgn
                out(r, 16) = .OpenDays
                out(r, 17) = .OpenDays * .UnitAmt * .Sgn

                If .UnitAmt = 0 Then
                    st = "Not matched - unit amount is zero"
                ElseIf .OpenDays = 0 And .MatchedDays > 0 Then
                    st = "Fully matched"
                ElseIf .MatchedDays = 0 Then
                    st = "Unmatched"
                Else
                    st = "Partially matched"
                End If
            Else
                st = "Not processed"
            End If
            out(r, 18) = st
            out(r, 19) = .note
        End With
    Next i

    BuildSummaryArray = out
End Function


'-------------------------------------------------------------------------------
' Number of collapsed day-runs, so the output array can be sized exactly.
' Only the grouped builders need this - the per-date builders know their size.
'-------------------------------------------------------------------------------
Private Function CountGroups(ByRef d() As TDay, ByRef idx() As Long, _
                             ByVal n As Long, ByVal pairMode As Boolean) As Long
    Dim i As Long, c As Long
    If n = 0 Then Exit Function
    c = 1
    For i = 2 To n
        If d(idx(i)).Prefix <> d(idx(i - 1)).Prefix _
           Or d(idx(i)).RowA <> d(idx(i - 1)).RowA _
           Or d(idx(i)).Dt <> d(idx(i - 1)).Dt + 1 _
           Or (pairMode And d(idx(i)).RowB <> d(idx(i - 1)).RowB) _
           Or (Not pairMode And d(idx(i)).Sgn <> d(idx(i - 1)).Sgn) Then
            c = c + 1
        End If
    Next i
    CountGroups = c
End Function


Private Function OpenSortKey(ByRef d As TDay) As String
    OpenSortKey = d.Prefix & SEP & Format$(d.RowA, "0000000") & SEP & _
                  Format$(d.Sgn + 1, "0") & SEP & Format$(d.Dt, "0000000")
End Function


' Header-only array, or Empty when the caller does not want a header.
Public Function EmptyResult(ByVal hdr As Variant, ByVal includeHeader As Boolean) As Variant
    Dim out() As Variant, i As Long
    If Not includeHeader Then
        EmptyResult = Empty
        Exit Function
    End If
    ReDim out(1 To 1, 1 To UBound(hdr) - LBound(hdr) + 1)
    For i = LBound(hdr) To UBound(hdr)
        out(1, i - LBound(hdr) + 1) = hdr(i)
    Next i
    EmptyResult = out
End Function


'===============================================================================
' Builders - ONE ROW PER DATE, nothing grouped
'-------------------------------------------------------------------------------
' Same arguments as the grouped builders above, so they swap at the call site.
' With no grouping there is no run to measure, so these need no CountGroups
' pass: the output has exactly n data rows.
'===============================================================================

' Columns: Unit Amount | Service Date | Matched Amount (+) | Matched Amount (-) |
'          Positive Row | Positive AC Code | Positive Ref | Positive Desc |
'          Negative Row | Negative AC Code | Negative Ref | Negative Desc
' The amounts are for that one day, so each is the Unit Amount.
Public Function BuildMatchedArrayPerDate(ByRef mt() As TDay, ByVal n As Long, _
                                         ByRef rws() As TRow, _
                                         ByVal includeHeader As Boolean) As Variant

    Dim out() As Variant, hdr As Variant
    Dim idx() As Long, ky() As String
    Dim i As Long, r As Long, base As Long, p As Long

    hdr = MatchedPerDateHeader()
    If n = 0 Then
        BuildMatchedArrayPerDate = EmptyResult(hdr, includeHeader)
        Exit Function
    End If

    ' Order by date, then the positive row, then the negative row.
    ' idx(i) = i with ky(i) describing element i is the convention QuickSortIdx
    ' needs, because it compares ky(idx(i)).
    ReDim idx(1 To n): ReDim ky(1 To n)
    For i = 1 To n
        idx(i) = i
        ky(i) = Format$(mt(i).Dt, "0000000") & SEP & _
                Format$(mt(i).RowA, "0000000") & SEP & _
                Format$(mt(i).RowB, "0000000")
    Next i
    QuickSortIdx ky, idx, 1, n

    base = IIf(includeHeader, 1, 0)
    ReDim out(1 To n + base, 1 To UBound(hdr) - LBound(hdr) + 1)
    If includeHeader Then
        For i = LBound(hdr) To UBound(hdr)
            out(1, i - LBound(hdr) + 1) = hdr(i)
        Next i
    End If

    r = base
    For i = 1 To n
        p = idx(i)
        r = r + 1

        out(r, 1) = mt(p).UnitAmt
        out(r, 2) = CDate(mt(p).Dt)
        out(r, 3) = mt(p).UnitAmt
        out(r, 4) = -(mt(p).UnitAmt)

        With rws(mt(p).RowA)
            out(r, 5) = .SrcRow
            out(r, 6) = .AC
            out(r, 7) = .Ref
            out(r, 8) = .Desc1
        End With
        With rws(mt(p).RowB)
            out(r, 9) = .SrcRow
            out(r, 10) = .AC
            out(r, 11) = .Ref
            out(r, 12) = .Desc1
        End With
    Next i

    BuildMatchedArrayPerDate = out
End Function


' Columns: Unit Amount | Service Date | Open Amount | Source Row | AC Code |
'          Reference Code | Trans Type | Trans Description1 |
'          Trans Description2 | Why Open
' Open Amount carries the sign of the row it came from.
Public Function BuildOpenArrayPerDate(ByRef op() As TDay, ByVal n As Long, _
                                      ByRef rws() As TRow, _
                                      ByVal includeHeader As Boolean) As Variant

    Dim out() As Variant, hdr As Variant
    Dim idx() As Long, ky() As String
    Dim i As Long, r As Long, base As Long, p As Long
    Dim why As String

    hdr = OpenPerDateHeader()
    If n = 0 Then
        BuildOpenArrayPerDate = EmptyResult(hdr, includeHeader)
        Exit Function
    End If

    ' Order by date, then the row, then the sign.
    ReDim idx(1 To n): ReDim ky(1 To n)
    For i = 1 To n
        idx(i) = i
        ky(i) = Format$(op(i).Dt, "0000000") & SEP & _
                Format$(op(i).RowA, "0000000") & SEP & _
                Format$(op(i).Sgn + 1, "0")
    Next i
    QuickSortIdx ky, idx, 1, n

    base = IIf(includeHeader, 1, 0)
    ReDim out(1 To n + base, 1 To UBound(hdr) - LBound(hdr) + 1)
    If includeHeader Then
        For i = LBound(hdr) To UBound(hdr)
            out(1, i - LBound(hdr) + 1) = hdr(i)
        Next i
    End If

    why = "No opposite-sign day agreeing on: " & CriteriaText()

    r = base
    For i = 1 To n
        p = idx(i)
        r = r + 1

        out(r, 1) = op(p).UnitAmt
        out(r, 2) = CDate(op(p).Dt)
        out(r, 3) = op(p).UnitAmt * op(p).Sgn

        With rws(op(p).RowA)
            out(r, 4) = .SrcRow
            out(r, 5) = .AC
            out(r, 6) = .Ref
            out(r, 7) = .TType
            out(r, 8) = .Desc1
            out(r, 9) = .Desc2
        End With
        out(r, 10) = why
    Next i

    BuildOpenArrayPerDate = out
End Function


'===============================================================================
' Matched days for dates you pass, with every value from both sides
'-------------------------------------------------------------------------------
'   GetMatchedDays                                    ' every matched date
'   GetMatchedDays "16/01/2026"                       ' one date
'   GetMatchedDays Array("16/01/2026", "17/01/2026")  ' several
'   GetMatchedDays Split("16/01/2026,31/01/2026", ",")
'   GetMatchedDays Sheet3.Range("A2:A20")             ' dates held in cells
'   GetMatchedDays DateSerial(2026, 1, 16)            ' a real Date
'   GetMatchedDays myDates, Sheets("Jan"), False      ' other source, no header
'
' Text dates are read day-first, following DAY_FIRST. Pass nothing, or a blank
' string, for every matched date. 26 columns: the service day, then eleven
' columns for the positive row and eleven for the negative row.
'===============================================================================
Public Function GetMatchedDays(Optional ByVal Dates As Variant = Empty, _
                               Optional ByVal Source As Variant = Empty, _
                               Optional ByVal includeHeader As Boolean = True) As Variant

    Dim ld As TLoadResult
    Dim mt() As TDay, nMt As Long
    Dim op() As TDay, nOp As Long
    Dim wanted As Object
    Dim keep() As Long, nKeep As Long
    Dim idx() As Long, ky() As String
    Dim out() As Variant, hdr As Variant
    Dim i As Long, r As Long, base As Long, p As Long

    hdr = MatchedDayHeader()

    ld = LoadRows(SourceToArray(Source))
    If ld.Count = 0 Then
        GetMatchedDays = EmptyResult(hdr, includeHeader)
        Exit Function
    End If

    RunMatch ld.Rows, ld.Count, mt, nMt, op, nOp
    If nMt = 0 Then
        GetMatchedDays = EmptyResult(hdr, includeHeader)
        Exit Function
    End If

    Set wanted = WantedDates(Dates)          ' Nothing = keep every date

    '--- pick the matched days asked for
    ReDim keep(1 To nMt)
    nKeep = 0
    For i = 1 To nMt
        If wanted Is Nothing Then
            nKeep = nKeep + 1
            keep(nKeep) = i
        ElseIf wanted.Exists(mt(i).Dt) Then
            nKeep = nKeep + 1
            keep(nKeep) = i
        End If
    Next i

    If nKeep = 0 Then
        GetMatchedDays = EmptyResult(hdr, includeHeader)
        Exit Function
    End If

    '--- order by date, then positive row, then negative row. idx holds
    '    positions WITHIN keep, because QuickSortIdx reads ky(idx(i)) - putting
    '    the mt positions in idx would index ky out of bounds.
    ReDim idx(1 To nKeep): ReDim ky(1 To nKeep)
    For i = 1 To nKeep
        idx(i) = i
        ky(i) = Format$(mt(keep(i)).Dt, "0000000") & SEP & _
                Format$(mt(keep(i)).RowA, "0000000") & SEP & _
                Format$(mt(keep(i)).RowB, "0000000")
    Next i
    QuickSortIdx ky, idx, 1, nKeep

    '--- build the output
    base = IIf(includeHeader, 1, 0)
    ReDim out(1 To nKeep + base, 1 To UBound(hdr) - LBound(hdr) + 1)
    If includeHeader Then
        For i = LBound(hdr) To UBound(hdr)
            out(1, i - LBound(hdr) + 1) = hdr(i)
        Next i
    End If

    r = base
    For i = 1 To nKeep
        p = keep(idx(i))                     ' the matched day, in output order
        r = r + 1
        out(r, 1) = CDate(mt(p).Dt)
        out(r, 2) = mt(p).UnitAmt
        out(r, 3) = mt(p).UnitAmt            ' this one day, positive side
        out(r, 4) = -(mt(p).UnitAmt)         ' this one day, negative side
        PutSide out, r, 5, ld.Rows(mt(p).RowA)
        PutSide out, r, 16, ld.Rows(mt(p).RowB)
    Next i

    GetMatchedDays = out
End Function


' Eleven columns of one source row, starting at column c.
Private Sub PutSide(ByRef out() As Variant, ByVal r As Long, ByVal c As Long, _
                    ByRef src As TRow)
    out(r, c) = src.SrcRow
    out(r, c + 1) = src.TransDate
    out(r, c + 2) = src.AC
    out(r, c + 3) = src.Ref
    out(r, c + 4) = src.TType
    out(r, c + 5) = src.Desc1
    out(r, c + 6) = src.Desc2
    out(r, c + 7) = src.qty
    out(r, c + 8) = src.Amt
    out(r, c + 9) = src.dFrom
    out(r, c + 10) = src.dTo
End Sub


'-------------------------------------------------------------------------------
' Turns whatever the caller passed into a set of date serials.
' Returns Nothing when no filter was given - meaning keep every date.
'-------------------------------------------------------------------------------
Private Function WantedDates(ByVal Dates As Variant) As Object

    Dim d As Object
    Dim v As Variant
    Dim ser As Long, okFlag As Boolean

    If IsEmpty(Dates) Then Exit Function              ' Nothing = no filter

    If Not IsObject(Dates) Then
        If Not IsArray(Dates) Then
            If Len(Trim$(CStr(Dates))) = 0 Then Exit Function   ' blank = no filter
        End If
    End If

    Set d = CreateObject("Scripting.Dictionary")

    If IsObject(Dates) Then
        If TypeName(Dates) = "Range" Then
            For Each v In Dates.Cells
                ser = DateToSerial(v.Value, okFlag)
                If okFlag Then
                    If Not d.Exists(ser) Then d.Add ser, True
                End If
            Next v
        Else                                           ' Collection, or similar
            For Each v In Dates
                ser = DateToSerial(v, okFlag)
                If okFlag Then
                    If Not d.Exists(ser) Then d.Add ser, True
                End If
            Next v
        End If

    ElseIf IsArray(Dates) Then
        For Each v In Dates                            ' works for 1-D and 2-D
            ser = DateToSerial(v, okFlag)
            If okFlag Then
                If Not d.Exists(ser) Then d.Add ser, True
            End If
        Next v

    Else
        ser = DateToSerial(Dates, okFlag)
        If okFlag Then d.Add ser, True
    End If

    If d.Count = 0 Then
        Err.Raise vbObjectError + 530, "WantedDates", _
                  "None of the dates passed could be read as a date. " & _
                  "Text dates are read day-first, e.g. 16/01/2026."
    End If

    Set WantedDates = d
End Function


'-------------------------------------------------------------------------------
' A date serial from a Date, a number, or day-first text. okFlag says whether it
' worked, so a stray blank in a range of dates is skipped rather than guessed at.
'-------------------------------------------------------------------------------
Private Function DateToSerial(ByVal v As Variant, ByRef okFlag As Boolean) As Long

    Dim s As String, p() As String
    Dim dd As Long, mm As Long, yy As Long, t As Long

    okFlag = False
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsError(v) Then Exit Function

    If VarType(v) = vbDate Then
        DateToSerial = CLng(CDbl(DateValue(CDate(v))))
        okFlag = True
        Exit Function
    End If

    If IsNumeric(v) Then
        If CDbl(v) > 1 Then                            ' already a date serial
            DateToSerial = CLng(Int(CDbl(v)))
            okFlag = True
        End If
        Exit Function
    End If

    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function

    s = Replace(Replace(Replace(s, ".", "/"), "-", "/"), " ", "")
    p = Split(s, "/")
    If UBound(p) <> 2 Then Exit Function
    If Not (IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2))) Then Exit Function

    If DAY_FIRST Then
        dd = CLng(p(0)): mm = CLng(p(1))
    Else
        dd = CLng(p(1)): mm = CLng(p(0))
    End If
    yy = CLng(p(2))
    If yy < 100 Then yy = yy + 2000

    If mm > 12 And dd <= 12 Then                       ' clearly the other way round
        t = dd: dd = mm: mm = t
    End If

    If dd < 1 Or mm < 1 Or mm > 12 Then Exit Function
    If dd > Day(DateSerial(yy, mm + 1, 0)) Then Exit Function

    DateToSerial = CLng(CDbl(DateSerial(yy, mm, dd)))
    okFlag = True
End Function


'===============================================================================
' Period parser
'===============================================================================
Private Function ParsePeriod(ByVal v As Variant, ByVal qty As Long, _
                             ByRef dFrom As Date, ByRef dTo As Date, _
                             ByRef note As String) As Boolean

    Dim s As String, mc As Object, d1 As Date, d2 As Date
    Dim nDays As Long, nm As Long, yy As Long
    Dim parts() As String

    note = vbNullString
    ParsePeriod = False

    If qty < 1 Then
        note = "QUANTITY MISSING OR ZERO"
        Exit Function
    End If

    ' A real date value, which is how Excel holds cells shown as "Feb-26" or
    ' "15-07-2026". Caught before the regex because reading them back as text
    ' would depend on the machine's locale.
    If VarType(v) = vbDate Then
        dFrom = DateValue(CDate(v))
        dTo = DateAdd("d", qty - 1, dFrom)
        note = "Single date + Qty"
        ParsePeriod = True
        Exit Function
    End If

    s = Trim$(CStr(v))
    If Len(s) = 0 Then
        note = "TRANS DESCRIPTION2 IS BLANK"
        Exit Function
    End If

    If rx Is Nothing Then
        Set rx = CreateObject("VBScript.RegExp")
        rx.Global = True
        rx.IgnoreCase = True
        rx.Pattern = "(\d{1,4})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})"
    End If

    Set mc = rx.Execute(s)

    If mc.Count >= 2 Then                       ' two date tokens = a range
        If Not TokenToDate(mc(0), d1, note) Then Exit Function
        If Not TokenToDate(mc(1), d2, note) Then Exit Function
        If d2 < d1 Then
            note = "TO DATE IS BEFORE FROM DATE"
            Exit Function
        End If
        dFrom = d1: dTo = d2
        nDays = DateDiff("d", d1, d2) + 1
        If nDays = qty Then
            note = Trim$(note & " Explicit range")
        Else
            note = Trim$(note & " QTY MISMATCH: range is " & nDays & _
                         " day(s), Qty says " & qty)
        End If
        ParsePeriod = True
        Exit Function

    ElseIf mc.Count = 1 Then                    ' one token = start + Qty - 1
        If Not TokenToDate(mc(0), d1, note) Then Exit Function
        dFrom = d1
        dTo = DateAdd("d", qty - 1, d1)
        note = Trim$(note & " Single date + Qty")
        ParsePeriod = True
        Exit Function
    End If

    ' month-name text such as "Feb-26" held as text rather than a date
    s = Replace(Replace(s, "/", "-"), " ", "-")
    parts = Split(s, "-")
    If UBound(parts) = 1 Then
        nm = MonthFromName(parts(0))
        If nm > 0 And IsNumeric(parts(1)) Then
            yy = CLng(parts(1))
            If yy < 100 Then yy = yy + 2000
            dFrom = DateSerial(yy, nm, 1)
            dTo = DateAdd("d", qty - 1, dFrom)
            note = "Month text + Qty"
            ParsePeriod = True
            Exit Function
        End If
    End If

    note = "COULD NOT READ PERIOD"
End Function


Private Function TokenToDate(ByVal m As Object, ByRef d As Date, _
                             ByRef note As String) As Boolean
    Dim a As Long, b As Long, yy As Long, dd As Long, mm As Long, t As Long

    TokenToDate = False
    a = CLng(m.SubMatches(0))
    b = CLng(m.SubMatches(1))
    yy = CLng(m.SubMatches(2))
    If yy < 100 Then yy = yy + 2000

    If DAY_FIRST Then
        dd = a: mm = b
    Else
        dd = b: mm = a
    End If

    If mm > 12 Then
        If dd <= 12 Then
            t = dd: dd = mm: mm = t
            note = Trim$(note & " AMBIGUOUS DATE ORDER - read as " & dd & "/" & mm & ";")
        Else
            note = "INVALID DATE '" & m.Value & "'"
            Exit Function
        End If
    End If

    If dd < 1 Or mm < 1 Or dd > Day(DateSerial(yy, mm + 1, 0)) Then
        note = "INVALID DATE '" & m.Value & "'"
        Exit Function
    End If

    d = DateSerial(yy, mm, dd)
    TokenToDate = True
End Function


Private Function MonthFromName(ByVal s As String) As Long
    Dim i As Long
    s = LCase$(Left$(Trim$(s), 3))
    For i = 1 To 12
        If LCase$(Format$(DateSerial(2000, i, 1), "mmm")) = s Then
            MonthFromName = i
            Exit Function
        End If
    Next i
    MonthFromName = 0
End Function


'===============================================================================
' Helpers
'===============================================================================
Private Function MatchPrefix(ByRef r As TRow) As String
    Dim s As String
    s = "U" & Format$(r.UnitAmt, "0.00####")
    If MATCH_SAME_AC_CODE Then s = s & "~A" & UCase$(r.AC)
    If MATCH_SAME_TRANS_DATE Then s = s & "~N" & UCase$(r.TransDate)
    If MATCH_SAME_AMOUNT Then s = s & "~M" & Format$(Abs(r.Amt), "0.00####")
    If MATCH_SAME_DESC1 Then s = s & "~D" & UCase$(r.Desc1)
    If MATCH_SAME_REF_CODE Then s = s & "~R" & UCase$(r.Ref)
    If MATCH_SAME_EXT_REF Then s = s & "~X" & UCase$(r.ExtRef)
    MatchPrefix = s
End Function


' Plain VBA instead of WorksheetFunction.Min / Max: those are COM calls into
' Excel, and RunMatch makes one per bucket - hundreds of thousands on a large
' extract. Same results, far cheaper.
Private Function MinL(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinL = a Else MinL = b
End Function


Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function


Private Function Nz(ByVal v As Variant) As Double
    If IsNumeric(v) Then Nz = CDbl(v) Else Nz = 0
End Function


' Readable text for a source value, independent of column width and locale.
Private Function ValAsText(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then
        ValAsText = vbNullString
    ElseIf IsError(v) Then
        ValAsText = vbNullString
    ElseIf VarType(v) = vbDate Then
        ValAsText = Format$(v, "dd/mm/yyyy")
    Else
        ValAsText = Trim$(CStr(v))
    End If
End Function


' Sorts positions, not records: swapping a Long is cheap, swapping a
' user-defined type copies the whole thing.
Private Sub QuickSortIdx(ByRef ky() As String, ByRef idx() As Long, _
                         ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, t As Long
    Dim p As String

    If lo >= hi Then Exit Sub
    i = lo: j = hi
    p = ky(idx((lo + hi) \ 2))
    Do While i <= j
        Do While ky(idx(i)) < p
            i = i + 1
        Loop
        Do While ky(idx(j)) > p
            j = j - 1
        Loop
        If i <= j Then
            t = idx(i): idx(i) = idx(j): idx(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QuickSortIdx ky, idx, lo, j
    If i < hi Then QuickSortIdx ky, idx, i, hi
End Sub

