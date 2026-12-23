Attribute VB_Name = "modToDateRange"
Option Explicit

'1 = consecutive days only. Use 3 to carry a range across a weekend.
Private Const MAX_GAP_DAYS As Long = 1

Public Sub RunDateRangeSummary()
    
    Dim ws As Worksheet, wsOut As Worksheet
    Dim src As Variant, result As Variant
    Dim lastRow As Long, col As Long, skipped As Long, n As Long

    Set ws = ThisWorkbook.Worksheets("Sheet2")

    For col = 1 To 3
        lastRow = Application.Max(lastRow, ws.Cells(ws.Rows.Count, col).End(xlUp).Row)
    Next col
    If lastRow < 2 Then
        MsgBox "No data found.", vbExclamation
        Exit Sub
    End If

    src = ws.Range("A2:C" & lastRow).Value
    
    BuildDateRanges src, result, skipped

    If IsEmpty(result) Then
        MsgBox "No valid rows found.", vbExclamation
        Exit Sub
    End If

    On Error Resume Next
    Set wsOut = ThisWorkbook.Worksheets("DateRange_Result")
    On Error GoTo 0
    If wsOut Is Nothing Then
        Set wsOut = ThisWorkbook.Worksheets.Add(After:=ws)
        wsOut.Name = "DateRange_Result"
    End If

    n = UBound(result, 1)
    With wsOut
        .Cells.Clear
        .Range("A1:D1").Value = Array("From Date", "To Date", "Total Amount", "Ref Numbers")
        .Range("A1:D1").Font.Bold = True
        .Range("A2:B2").Resize(n).NumberFormat = "dd-mmm-yyyy"
        .Range("C2").Resize(n).NumberFormat = "#,##0.00"
        .Range("D2").Resize(n).NumberFormat = "@"
        .Range("A2").Resize(n, 4).Value = result
        .Columns("A:D").AutoFit
    End With

    If skipped > 0 Then
        MsgBox skipped & " row(s) skipped: invalid date or amount.", vbExclamation
    End If
End Sub

'Input : src(1 To n, 1 To 3) = Date, Amount, Ref
'Output: result(1 To m, 1 To 4) = From, To, Total, Refs (Empty if no valid rows)
'A date never appears twice in the same range. A repeated date extends
'another open range, or starts a new one.
Public Sub BuildDateRanges(ByRef src As Variant, ByRef result As Variant, _
                           ByRef skippedRows As Long)
    Dim n As Long, i As Long, k As Long, c As Long, cnt As Long, m As Long
    Dim j As Long, r As Long, w As Long, na As Long, found As Long
    Dim dt() As Long, idx() As Long, endD() As Long, act() As Long
    Dim tmp() As Variant, out() As Variant
    Dim ref As String

    result = Empty
    skippedRows = 0
    n = UBound(src, 1)
    ReDim dt(1 To n)
    ReDim idx(1 To n)

    'Keep valid rows
    For i = 1 To n
        If IsDate(src(i, 1)) And IsNumeric(src(i, 2)) Then
            cnt = cnt + 1
            idx(cnt) = i
            dt(i) = Int(CDbl(CDate(src(i, 1))))
        ElseIf Len(CStr(src(i, 1)) & CStr(src(i, 2)) & CStr(src(i, 3))) > 0 Then
            skippedRows = skippedRows + 1
        End If
    Next i
    If cnt = 0 Then Exit Sub

    SortIndex idx, dt, 1, cnt

    ReDim tmp(1 To cnt, 1 To 4)
    ReDim endD(1 To cnt)   'last date of each range
    ReDim act(1 To cnt)    'ranges that can still be extended

    For k = 1 To cnt
        i = idx(k)
        found = 0
        w = 0

        'Drop ranges that are too old; pick the first range ending before this date
        For j = 1 To na
            r = act(j)
            If dt(i) - endD(r) <= MAX_GAP_DAYS Then
                w = w + 1
                act(w) = r
                If found = 0 And endD(r) < dt(i) Then found = r
            End If
        Next j
        na = w

        If found = 0 Then   'no range can take this date, so start a new one
            m = m + 1
            found = m
            tmp(m, 1) = CDate(dt(i))
            tmp(m, 3) = CCur(0)
            tmp(m, 4) = ""
            na = na + 1
            act(na) = m
        End If

        endD(found) = dt(i)
        tmp(found, 2) = CDate(dt(i))
        tmp(found, 3) = tmp(found, 3) + CCur(src(i, 2))

        ref = Trim$(CStr(src(i, 3)))
        If Len(ref) > 0 Then
            If Len(tmp(found, 4)) > 0 Then tmp(found, 4) = tmp(found, 4) & ", "
            tmp(found, 4) = tmp(found, 4) & ref
        End If
    Next k

    'Trim to the exact size
    ReDim out(1 To m, 1 To 4)
    For k = 1 To m
        For c = 1 To 4
            out(k, c) = tmp(k, c)
        Next c
    Next k
    result = out
End Sub


'Input : src(1 To n, 1 To 3) = Date, Amount, Ref
'Output: result(1 To m, 1 To 4) = From, To, Total, Refs (Empty if no valid rows)
'It clubbed duplicate date into single date range
Public Sub BuildDateRanges2(ByRef src As Variant, ByRef result As Variant, _
                           ByRef skippedRows As Long)
    
    Dim n As Long, i As Long, k As Long, c As Long, cnt As Long, m As Long
    Dim dt() As Long, idx() As Long
    Dim tmp() As Variant, out() As Variant
    Dim newRange As Boolean, ref As String

    result = Empty
    skippedRows = 0
    n = UBound(src, 1)
    ReDim dt(1 To n)
    ReDim idx(1 To n)

    'Keep valid rows
    For i = 1 To n
        If IsDate(src(i, 1)) And IsNumeric(src(i, 2)) Then
            cnt = cnt + 1
            idx(cnt) = i
            dt(i) = Int(CDbl(CDate(src(i, 1))))
        ElseIf Len(CStr(src(i, 1)) & CStr(src(i, 2)) & CStr(src(i, 3))) > 0 Then
            skippedRows = skippedRows + 1
        End If
    Next i
    If cnt = 0 Then Exit Sub

    SortIndex idx, dt, 1, cnt

    'Group into ranges
    ReDim tmp(1 To cnt, 1 To 4)
    For k = 1 To cnt
        i = idx(k)

        If m = 0 Then
            newRange = True
        Else
            newRange = (dt(i) - CLng(tmp(m, 2)) > MAX_GAP_DAYS)
        End If

        If newRange Then
            m = m + 1
            tmp(m, 1) = CDate(dt(i))
            tmp(m, 3) = CCur(0)
            tmp(m, 4) = ""
        End If

        tmp(m, 2) = CDate(dt(i))
        tmp(m, 3) = tmp(m, 3) + CCur(src(i, 2))

        ref = Trim$(CStr(src(i, 3)))
        If Len(ref) > 0 Then
            If Len(tmp(m, 4)) > 0 Then tmp(m, 4) = tmp(m, 4) & ", "
            tmp(m, 4) = tmp(m, 4) & ref
        End If
    Next k

    'Trim to the exact size
    ReDim out(1 To m, 1 To 4)
    For k = 1 To m
        For c = 1 To 4
            out(k, c) = tmp(k, c)
        Next c
    Next k
    result = out
End Sub

'Quicksort of row numbers by date, then by original row order
Private Sub SortIndex(ByRef idx() As Long, ByRef dt() As Long, _
                      ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Long, t As Long
    i = lo: j = hi
    p = idx((lo + hi) \ 2)

    Do While i <= j
        Do While dt(idx(i)) < dt(p) Or (dt(idx(i)) = dt(p) And idx(i) < p)
            i = i + 1
        Loop
        Do While dt(idx(j)) > dt(p) Or (dt(idx(j)) = dt(p) And idx(j) > p)
            j = j - 1
        Loop
        If i <= j Then
            t = idx(i): idx(i) = idx(j): idx(j) = t
            i = i + 1
            j = j - 1
        End If
    Loop

    If lo < j Then SortIndex idx, dt, lo, j
    If i < hi Then SortIndex idx, dt, i, hi
End Sub

