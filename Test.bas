Attribute VB_Name = "Test"
Option Explicit

Public Sub Test()
    
    Dim arr As Variant
    
    arr = modCareHomeDateMatch.GetMatchedDates()
    
    Debug.Print "Hello"


End Sub


Sub test2()


    Dim src As Variant
    Dim resultArr As Variant
    Dim mt() As TDay, nMt As Long
    Dim op() As TDay, nOp As Long
    Dim ld As TLoadResult
    Dim includeHeader As Boolean
    
    Dim matchedDates As Variant
    Dim openDates As Variant
    Dim rowSummary As Variant
    
    
    includeHeader = True
'    Dim mt() As TDay, nMt As Long
'    Dim op() As TDay, nOp As Long
    
    ld = modCareHomeDateMatch.LoadSourceRows()
    resultArr = LoadedRowsToArray(ld, True)
    
    If ld.Count = 0 Then
        matchedDates = EmptyResult(MatchedHeader(), includeHeader)
        openDates = EmptyResult(OpenHeader(), includeHeader)
        'rowSummary = EmptyResult(SummaryHeader(), includeHeader)
        Exit Sub
    End If
    
    RunMatch ld.Rows, ld.Count, mt, nMt, op, nOp
    openDates = BuildOpenArrayPerDate(op, nOp, ld.Rows, includeHeader)
        
    'openDates = BuildOpenArray(op, nOp, ld.Rows, includeHeader)
    matchedDates = BuildMatchedArrayPerDate(mt, nMt, ld.Rows, includeHeader)
    
    
    Dim wsOutLoadRows As Worksheet
    Dim wsOutOpenDates As Worksheet
    Dim wsOutMatchedDates As Worksheet
    
    Set wsOutOpenDates = ThisWorkbook.Worksheets("OutOpenDates")
    Set wsOutLoadRows = ThisWorkbook.Worksheets("OutLoadRows")
    Set wsOutMatchedDates = ThisWorkbook.Worksheets("OutMatchedRows")
    
    wsOutLoadRows.Cells.Clear
    wsOutOpenDates.Cells.Clear
    wsOutMatchedDates.Cells.Clear
    
    ArrayUtil.writeArrayToRangeSafe wsOutLoadRows.Range("A1"), resultArr
    ArrayUtil.writeArrayToRangeSafe wsOutOpenDates.Range("A1"), openDates
    ArrayUtil.writeArrayToRangeSafe wsOutMatchedDates.Range("A1"), matchedDates
    

End Sub
