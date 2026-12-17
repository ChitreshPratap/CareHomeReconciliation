VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCareHomeMatcher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' The engine. Load -> match -> collapse -> hand back results.
'-------------------------------------------------------------------------------
'   Dim m As clsCareHomeMatcher
'   Set m = New clsCareHomeMatcher
'   m.Criteria.Enabled(chcAcCode) = False        ' optional
'   m.Execute                                    ' optional: pass a source
'   arr = m.MatchedArray
'
' Any result property runs Execute by itself if it has not been run. After
' changing Criteria, Columns or the parser, call Execute again.
'
' Rows are expanded to individual service days before matching, so partial
' overlaps resolve correctly: +23/07-31/07 (9d) against -23/07-30/07 (8d)
' matches 8 days and leaves 31/07 open.
'
' The sign of a row comes ONLY from the Amount column. Trans Type is never used
' for it - the data carries negative Invoices and positive Receipts.
'===============================================================================

Private mCriteria    As clsMatchCriteria
Private mParser      As clsPeriodParser
Private mCols        As TColumns
Private mSheetName   As String
Private mFirstRow    As Long

Private mLoad        As TLoadResult
Private mMatchDays() As TDay
Private mNMatch      As Long
Private mOpenDays()  As TDay
Private mNOpen       As Long
Private mMatchedRuns As TRunList
Private mOpenRuns    As TRunList
Private mExecuted    As Boolean


Private Sub Class_Initialize()
    Set mCriteria = New clsMatchCriteria
    Set mParser = New clsPeriodParser
    mCols = DefaultColumns()
    mSheetName = "Sheet1"
    mFirstRow = 2
End Sub


Private Sub Class_Terminate()
    Set mCriteria = Nothing
    Set mParser = Nothing
End Sub


'===============================================================================
' Configuration
'===============================================================================
Public Property Get Criteria() As clsMatchCriteria
    Set Criteria = mCriteria
End Property

Public Property Set Criteria(ByVal value As clsMatchCriteria)
    Set mCriteria = value
    mExecuted = False
End Property


Public Property Get Parser() As clsPeriodParser
    Set Parser = mParser
End Property

Public Property Set Parser(ByVal value As clsPeriodParser)
    Set mParser = value
    mExecuted = False
End Property


Public Property Get Columns() As TColumns
    Columns = mCols
End Property

Public Property Let Columns(ByRef value As TColumns)
    mCols = value
    mExecuted = False
End Property


Public Property Get SourceSheetName() As String
    SourceSheetName = mSheetName
End Property

Public Property Let SourceSheetName(ByVal value As String)
    mSheetName = value
    mExecuted = False
End Property


Public Property Get FirstDataRow() As Long
    FirstDataRow = mFirstRow
End Property

Public Property Let FirstDataRow(ByVal value As Long)
    mFirstRow = value
    mExecuted = False
End Property


'===============================================================================
' Run
'   Source: omitted - the sheet named by SourceSheetName in ThisWorkbook
'           a Worksheet, a Range, or a 2-D array as returned by Range.Value
'   An array is expected to start at sheet row 1, so reported row numbers line
'   up with the real worksheet rows.
'===============================================================================
Public Sub Execute(Optional ByVal Source As Variant = Empty)
    mLoad = LoadRows(SourceToArray(Source))

    mNMatch = 0
    mNOpen = 0
    If mLoad.Count > 0 Then RunMatch

    mMatchedRuns = GetRuns(mMatchDays, mNMatch, True)
    mOpenRuns = GetRuns(mOpenDays, mNOpen, False)
    mExecuted = True
End Sub


' Loads and parses without matching. Matched Days and Open Days stay zero.
Public Function LoadOnly(Optional ByVal Source As Variant = Empty) As TLoadResult
    LoadOnly = LoadRows(SourceToArray(Source))
End Function


' Stage 0 on its own: the source resolved to a 2-D array. Useful when you want
' to read the sheet once and then run several configurations over the same data.
Public Function SourceArray(Optional ByVal Source As Variant = Empty) As Variant
    SourceArray = SourceToArray(Source)
End Function


Private Sub EnsureExecuted()
    If Not mExecuted Then Execute
End Sub


'===============================================================================
' Results as typed records
'===============================================================================
Public Property Get LoadedRows() As TLoadResult
    EnsureExecuted
    LoadedRows = mLoad
End Property

Public Property Get MatchedRuns() As TRunList
    EnsureExecuted
    MatchedRuns = mMatchedRuns
End Property

Public Property Get OpenRuns() As TRunList
    EnsureExecuted
    OpenRuns = mOpenRuns
End Property

Public Property Get MatchedDayCount() As Long
    EnsureExecuted
    MatchedDayCount = mNMatch
End Property

Public Property Get OpenDayCount() As Long
    EnsureExecuted
    OpenDayCount = mNOpen
End Property


'===============================================================================
' Results as 1-based 2-D Variant arrays, ready for a worksheet
'===============================================================================
Public Function MatchedArray(Optional ByVal IncludeHeader As Boolean = True) As Variant
    EnsureExecuted
    MatchedArray = RunsToMatchedArray(mMatchedRuns, IncludeHeader)
End Function


Public Function OpenArray(Optional ByVal IncludeHeader As Boolean = True) As Variant
    EnsureExecuted
    OpenArray = RunsToOpenArray(mOpenRuns, IncludeHeader)
End Function


Public Function SummaryArray(Optional ByVal IncludeHeader As Boolean = True) As Variant
    EnsureExecuted
    SummaryArray = BuildSummaryArray(IncludeHeader)
End Function


'===============================================================================
' Stage 0 - normalise whatever the caller passed into a 2-D array of A:J
'===============================================================================
Private Function SourceToArray(ByVal Source As Variant) As Variant

    Dim ws As Worksheet, lastRow As Long

    If IsEmpty(Source) Then
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(mSheetName)
        On Error GoTo 0
        If ws Is Nothing Then
            Err.Raise vbObjectError + 513, "clsCareHomeMatcher.SourceToArray", _
                      "Sheet '" & mSheetName & "' not found. Set SourceSheetName, " & _
                      "or pass a Worksheet, Range or array to Execute."
        End If
    ElseIf TypeName(Source) = "Worksheet" Then
        Set ws = Source
    ElseIf TypeName(Source) = "Range" Then
        SourceToArray = RangeToArray(Source)
        Exit Function
    ElseIf IsArray(Source) Then
        If DimCount(Source) <> 2 Then
            Err.Raise vbObjectError + 514, "clsCareHomeMatcher.SourceToArray", _
                      "Source array must be two-dimensional (as returned by Range.Value)."
        End If
        SourceToArray = Source
        Exit Function
    Else
        Err.Raise vbObjectError + 515, "clsCareHomeMatcher.SourceToArray", _
                  "Source must be a Worksheet, a Range, a 2-D array, or omitted."
    End If

    lastRow = ws.Cells(ws.Rows.Count, mCols.AcCode).End(xlUp).Row
    If lastRow < mFirstRow Then
        SourceToArray = Empty
        Exit Function
    End If

    SourceToArray = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, mCols.LastCol)).Value
End Function


Private Function RangeToArray(ByVal rng As Range) As Variant
    Dim v As Variant, a() As Variant
    v = rng.Value
    If Not IsArray(v) Then                       ' single cell
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = v
        RangeToArray = a
    Else
        RangeToArray = v
    End If
End Function


'===============================================================================
' Stage 1 - raw values in, typed records out
'===============================================================================
Private Function LoadRows(ByVal src As Variant) As TLoadResult

    Dim res As TLoadResult
    Dim i As Long, n As Long
    Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long, rStart As Long

    res.Count = 0

    If IsEmpty(src) Then GoTo Finish
    If Not IsArray(src) Then GoTo Finish
    If DimCount(src) <> 2 Then
        Err.Raise vbObjectError + 517, "clsCareHomeMatcher.LoadRows", _
                  "Source array must be two-dimensional (as returned by Range.Value)."
    End If

    r1 = LBound(src, 1): r2 = UBound(src, 1)
    c1 = LBound(src, 2): c2 = UBound(src, 2)

    If c2 - c1 + 1 < mCols.LastCol Then
        Err.Raise vbObjectError + 516, "clsCareHomeMatcher.LoadRows", _
                  "Source needs at least " & mCols.LastCol & " columns; got " & _
                  (c2 - c1 + 1) & "."
    End If

    rStart = MaxL(r1, mFirstRow)
    If r2 < rStart Then GoTo Finish              ' header only, or empty

    ReDim res.Rows(1 To r2 - rStart + 1)         ' sized once to the maximum
    n = 0

    For i = rStart To r2
        ' Keep a row if EITHER key field has something: a row missing its AC
        ' Code is a data problem to report, not one to silently drop.
        If Len(ValAsText(src(i, mCols.AcCode))) > 0 _
           Or Len(ValAsText(src(i, mCols.Desc2))) > 0 Then

            n = n + 1
            FillRow res.Rows(n), src, i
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


Private Sub FillRow(ByRef r As TRow, ByVal src As Variant, ByVal i As Long)
    With r
        .SrcRow = i
        .TransDate = ValAsText(src(i, mCols.DateCol))
        .AC = ValAsText(src(i, mCols.AcCode))
        .Ref = ValAsText(src(i, mCols.RefCode))
        .TType = ValAsText(src(i, mCols.TransType))
        .ExtRef = ValAsText(src(i, mCols.ExtRef))
        .Desc1 = ValAsText(src(i, mCols.Desc1))
        .Desc2 = ValAsText(src(i, mCols.Desc2))
        .UnitAmt = Nz(src(i, mCols.UnitAmt))
        .Qty = CLng(Nz(src(i, mCols.Qty)))
        .Amt = Nz(src(i, mCols.Amount))
        .Sgn = IIf(.Amt < 0, -1, 1)
        .IsOK = mParser.Parse(src(i, mCols.Desc2), .Qty, .DFrom, .DTo, .Note)

        ' These annotate; they never reject a row.
        If .IsOK Then
            If Abs(Abs(.Amt) - Abs(.UnitAmt * .Qty)) > 0.005 Then
                .Note = Trim$(.Note & " / AMOUNT <> UNIT x QTY")
            End If
            If .UnitAmt = 0 Then .Note = Trim$(.Note & " / UNIT AMOUNT IS ZERO")
        End If
    End With
End Sub


'===============================================================================
' Stage 2 - expand to days and pair them off
'===============================================================================
Private Sub RunMatch()

    Dim dPos As Object, dNeg As Object, dKeys As Object
    Dim i As Long, j As Long, dSer As Long
    Dim k As String, pfx As String
    Dim vK As Variant, cP As Collection, cN As Collection
    Dim nP As Long, nN As Long, nM As Long

    Set dPos = CreateObject("Scripting.Dictionary")
    Set dNeg = CreateObject("Scripting.Dictionary")
    Set dKeys = CreateObject("Scripting.Dictionary")

    ' --- explode: one entry per service day, holding only the row index
    For i = 1 To mLoad.Count
        If mLoad.Rows(i).IsOK And mLoad.Rows(i).UnitAmt <> 0 Then
            pfx = mCriteria.KeyFor(mLoad.Rows(i))
            For dSer = CLng(CDbl(mLoad.Rows(i).DFrom)) To CLng(CDbl(mLoad.Rows(i).DTo))
                k = pfx & KEY_SEP & CStr(dSer)
                If Not dKeys.Exists(k) Then dKeys.Add k, pfx
                If mLoad.Rows(i).Sgn > 0 Then
                    If Not dPos.Exists(k) Then dPos.Add k, New Collection
                    dPos(k).Add i
                Else
                    If Not dNeg.Exists(k) Then dNeg.Add k, New Collection
                    dNeg(k).Add i
                End If
            Next dSer
        End If
    Next i

    ReDim mMatchDays(1 To MaxL(dKeys.Count, 1))
    ReDim mOpenDays(1 To MaxL(dKeys.Count, 1))
    mNMatch = 0
    mNOpen = 0

    ' --- pair off: min(positives, negatives) match, the remainder is open
    For Each vK In dKeys.Keys
        k = CStr(vK)
        Set cP = Nothing: Set cN = Nothing
        If dPos.Exists(k) Then Set cP = dPos(k)
        If dNeg.Exists(k) Then Set cN = dNeg(k)
        nP = 0: If Not cP Is Nothing Then nP = cP.Count
        nN = 0: If Not cN Is Nothing Then nN = cN.Count
        nM = MinL(nP, nN)

        pfx = CStr(dKeys(k))
        dSer = CLng(Mid$(k, InStrRev(k, KEY_SEP) + 1))

        For j = 1 To nM                          ' paired, FIFO within the date
            AddMatchedDay pfx, dSer, cP(j), cN(j)
        Next j

        For j = nM + 1 To nP                     ' leftover positives
            AddOpenDay pfx, dSer, cP(j), 1
        Next j

        For j = nM + 1 To nN                     ' leftover negatives
            AddOpenDay pfx, dSer, cN(j), -1
        Next j
    Next vK
End Sub


Private Sub AddMatchedDay(ByVal pfx As String, ByVal dSer As Long, _
                          ByVal rowA As Long, ByVal rowB As Long)
    mNMatch = mNMatch + 1
    If mNMatch > UBound(mMatchDays) Then ReDim Preserve mMatchDays(1 To mNMatch * 2)
    With mMatchDays(mNMatch)
        .Prefix = pfx
        .Dt = dSer
        .RowA = rowA
        .RowB = rowB
        .UnitAmt = mLoad.Rows(rowA).UnitAmt
    End With
    mLoad.Rows(rowA).MatchedDays = mLoad.Rows(rowA).MatchedDays + 1
    mLoad.Rows(rowB).MatchedDays = mLoad.Rows(rowB).MatchedDays + 1
End Sub


Private Sub AddOpenDay(ByVal pfx As String, ByVal dSer As Long, _
                       ByVal theRow As Long, ByVal sgn As Integer)
    mNOpen = mNOpen + 1
    If mNOpen > UBound(mOpenDays) Then ReDim Preserve mOpenDays(1 To mNOpen * 2)
    With mOpenDays(mNOpen)
        .Prefix = pfx
        .Dt = dSer
        .RowA = theRow
        .Sgn = sgn
        .UnitAmt = mLoad.Rows(theRow).UnitAmt
    End With
    mLoad.Rows(theRow).OpenDays = mLoad.Rows(theRow).OpenDays + 1
End Sub


'===============================================================================
' Stage 3 - collapse consecutive days into runs
'   pairMode True  : matched days, identified by their pair of rows
'   pairMode False : open days, identified by one row plus its sign
'===============================================================================
Private Function GetRuns(ByRef d() As TDay, ByVal n As Long, _
                         ByVal pairMode As Boolean) As TRunList
    Dim srt() As TDay
    Dim emptyList As TRunList

    If n = 0 Then
        GetRuns = emptyList
        Exit Function
    End If

    srt = SortedDays(d, n, pairMode)
    GetRuns = CollapseToRuns(srt, n, pairMode)
End Function


' The first n days of d, in run order. The caller's array is left untouched.
Private Function SortedDays(ByRef d() As TDay, ByVal n As Long, _
                            ByVal pairMode As Boolean) As TDay()
    Dim out() As TDay
    Dim idx() As Long, ky() As String
    Dim i As Long

    If n = 0 Then Exit Function                  ' unallocated array

    ReDim idx(1 To n): ReDim ky(1 To n)
    For i = 1 To n
        idx(i) = i
        ky(i) = SortKey(d(i), pairMode)
    Next i

    QuickSortIdx ky, idx, 1, n

    ReDim out(1 To n)
    For i = 1 To n
        out(i) = d(idx(i))
    Next i

    SortedDays = out
End Function


' Numbers are zero-padded because this is a STRING comparison: without padding
' "10" would sort before "9" and every run would fragment.
Private Function SortKey(ByRef d As TDay, ByVal pairMode As Boolean) As String
    Dim second As String
    If pairMode Then
        second = Format$(d.RowB, "0000000")
    Else
        second = Format$(d.Sgn + 1, "0")
    End If
    SortKey = d.Prefix & KEY_SEP & Format$(d.RowA, "0000000") & KEY_SEP & _
              second & KEY_SEP & Format$(d.Dt, "0000000")
End Function


' Does this day continue the run, or start a new one?
' This is the ONLY place the grouping rule is written down.
Private Function SameRun(ByRef dy As TDay, ByRef rn As TRun, _
                         ByVal pairMode As Boolean) As Boolean
    If dy.Prefix <> rn.Prefix Then Exit Function
    If dy.RowA <> rn.RowA Then Exit Function
    If dy.Dt <> rn.DtTo + 1 Then Exit Function   ' must follow the last day
    If pairMode Then
        If dy.RowB <> rn.RowB Then Exit Function ' counterparty changed
    Else
        If dy.Sgn <> rn.Sgn Then Exit Function
    End If
    SameRun = True
End Function


' Folds sorted days into one record per date range. Because this grows a 1-D
' array it sizes itself as it goes - no counting pass needed.
Private Function CollapseToRuns(ByRef d() As TDay, ByVal n As Long, _
                                ByVal pairMode As Boolean) As TRunList
    Dim res As TRunList
    Dim i As Long, c As Long
    Dim extend As Boolean

    res.Count = 0
    If n = 0 Then GoTo Finish

    ReDim res.Runs(1 To n)                       ' worst case: every day alone
    c = 0

    For i = 1 To n
        extend = False
        If c > 0 Then extend = SameRun(d(i), res.Runs(c), pairMode)

        If extend Then
            res.Runs(c).DtTo = d(i).Dt
            res.Runs(c).Days = res.Runs(c).Days + 1
        Else
            c = c + 1
            With res.Runs(c)
                .Prefix = d(i).Prefix
                .UnitAmt = d(i).UnitAmt
                .DtFrom = d(i).Dt
                .DtTo = d(i).Dt
                .Days = 1
                .RowA = d(i).RowA
                .RowB = d(i).RowB
                .Sgn = d(i).Sgn
            End With
        End If
    Next i

    If c = 0 Then
        Erase res.Runs
    ElseIf c < UBound(res.Runs) Then
        ReDim Preserve res.Runs(1 To c)
    End If
    res.Count = c

Finish:
    CollapseToRuns = res
End Function


'===============================================================================
' Stage 4 - runs and records into output arrays
'===============================================================================
Private Function NewOutput(ByVal hdr As Variant, ByVal nDataRows As Long, _
                           ByVal IncludeHeader As Boolean) As Variant
    Dim out() As Variant
    Dim i As Long, nRows As Long

    nRows = nDataRows + IIf(IncludeHeader, 1, 0)
    If nRows = 0 Then
        NewOutput = Empty
        Exit Function
    End If

    ReDim out(1 To nRows, 1 To UBound(hdr) - LBound(hdr) + 1)

    If IncludeHeader Then
        For i = LBound(hdr) To UBound(hdr)       ' Array() is 0-based
            out(1, i - LBound(hdr) + 1) = hdr(i)
        Next i
    End If

    NewOutput = out
End Function


Private Function RunsToMatchedArray(ByRef rl As TRunList, _
                                    ByVal IncludeHeader As Boolean) As Variant
    Dim out As Variant
    Dim i As Long, r As Long

    out = NewOutput(MatchedHeader(), rl.Count, IncludeHeader)
    If IsEmpty(out) Then Exit Function

    r = IIf(IncludeHeader, 1, 0)
    For i = 1 To rl.Count
        r = r + 1
        With rl.Runs(i)
            out(r, 1) = .UnitAmt
            out(r, 2) = CDate(.DtFrom)
            out(r, 3) = CDate(.DtTo)
            out(r, 4) = .Days
            out(r, 5) = .Days * .UnitAmt
            out(r, 6) = -(.Days * .UnitAmt)
        End With
        PutRowInfo out, r, 7, mLoad.Rows(rl.Runs(i).RowA)
        PutRowInfo out, r, 11, mLoad.Rows(rl.Runs(i).RowB)
    Next i

    RunsToMatchedArray = out
End Function


' Source Row / AC Code / Reference Code / Trans Description1, starting at col c.
Private Sub PutRowInfo(ByRef out As Variant, ByVal r As Long, ByVal c As Long, _
                       ByRef src As TRow)
    out(r, c) = src.SrcRow
    out(r, c + 1) = src.AC
    out(r, c + 2) = src.Ref
    out(r, c + 3) = src.Desc1
End Sub


Private Function RunsToOpenArray(ByRef rl As TRunList, _
                                 ByVal IncludeHeader As Boolean) As Variant
    Dim out As Variant
    Dim i As Long, r As Long
    Dim why As String

    out = NewOutput(OpenHeader(), rl.Count, IncludeHeader)
    If IsEmpty(out) Then Exit Function

    why = "No opposite-sign day agreeing on: " & mCriteria.Describe

    r = IIf(IncludeHeader, 1, 0)
    For i = 1 To rl.Count
        r = r + 1
        With rl.Runs(i)
            out(r, 1) = .UnitAmt
            out(r, 2) = CDate(.DtFrom)
            out(r, 3) = CDate(.DtTo)
            out(r, 4) = .Days
            out(r, 5) = .Days * .UnitAmt * .Sgn
        End With
        With mLoad.Rows(rl.Runs(i).RowA)
            out(r, 6) = .SrcRow
            out(r, 7) = .AC
            out(r, 8) = .Ref
            out(r, 9) = .TType
            out(r, 10) = .Desc1
            out(r, 11) = .Desc2
        End With
        out(r, 12) = why
    Next i

    RunsToOpenArray = out
End Function


Private Function BuildSummaryArray(ByVal IncludeHeader As Boolean) As Variant
    Dim out As Variant
    Dim i As Long, r As Long

    out = NewOutput(SummaryHeader(), mLoad.Count, IncludeHeader)
    If IsEmpty(out) Then Exit Function

    r = IIf(IncludeHeader, 1, 0)
    For i = 1 To mLoad.Count
        r = r + 1
        With mLoad.Rows(i)
            out(r, 1) = .SrcRow
            out(r, 2) = .TransDate
            out(r, 3) = .AC
            out(r, 4) = .Ref
            out(r, 5) = .TType
            out(r, 6) = .Desc1
            out(r, 7) = .Desc2
            out(r, 8) = .UnitAmt
            out(r, 9) = .Qty
            out(r, 10) = .Amt

            If .IsOK Then
                out(r, 11) = .DFrom
                out(r, 12) = .DTo
                out(r, 13) = DateDiff("d", .DFrom, .DTo) + 1
                out(r, 14) = .MatchedDays
                out(r, 15) = .MatchedDays * .UnitAmt * .Sgn
                out(r, 16) = .OpenDays
                out(r, 17) = .OpenDays * .UnitAmt * .Sgn
            End If

            out(r, 19) = .Note
        End With
        out(r, 18) = RowStatus(mLoad.Rows(i))
    Next i

    BuildSummaryArray = out
End Function


Private Function RowStatus(ByRef r As TRow) As String
    If Not r.IsOK Then
        RowStatus = "Not processed"
    ElseIf r.UnitAmt = 0 Then
        RowStatus = "Not matched - unit amount is zero"
    ElseIf r.MatchedDays = 0 Then
        RowStatus = "Unmatched"
    ElseIf r.OpenDays = 0 Then
        RowStatus = "Fully matched"
    Else
        RowStatus = "Partially matched"
    End If
End Function


'===============================================================================
' Headers. The writer formats by header text, so these names matter: a column
' whose header contains "Date" is formatted as a date, "Amount" as money.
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
