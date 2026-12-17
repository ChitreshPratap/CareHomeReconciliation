Attribute VB_Name = "modCareHomeRun"
Option Explicit

'===============================================================================
' Care Home - entry points
'-------------------------------------------------------------------------------
' Everything you would run from Alt+F8, plus thin wrappers that keep the old
' function names working so existing calls do not have to change.
'
'   RunCareHomeMatch    match and write the three result sheets
'   DumpLoadedRows      write the loader output, before matching
'   CompareCriteria     same data under several rules, side by side
'===============================================================================

Private Const SH_MATCHED As String = "Matched Dates"
Private Const SH_OPEN    As String = "Open Dates"
Private Const SH_SUMMARY As String = "Row Summary"
Private Const SH_LOADED  As String = "Loaded Rows"
Private Const SH_COMPARE As String = "Criteria Comparison"


'===============================================================================
' A ready-to-use matcher. Configure it, then Execute.
'
'   Dim m As clsCareHomeMatcher
'   Set m = NewMatcher
'   m.Criteria.Enabled(chcAcCode) = False
'   m.Execute
'===============================================================================
Public Function NewMatcher() As clsCareHomeMatcher
    Set NewMatcher = New clsCareHomeMatcher
End Function


'===============================================================================
' Alt+F8 entry points
'===============================================================================
Public Sub RunCareHomeMatch()
    Dim m As clsCareHomeMatcher
    Set m = New clsCareHomeMatcher
    m.Execute

    modCareHomeWriter.WriteResults m

    MsgBox "Matched on: " & m.Criteria.Describe & vbCrLf & vbCrLf & _
           Format$(m.LoadedRows.Count, "#,##0") & " rows read" & vbCrLf & _
           Format$(m.MatchedDayCount, "#,##0") & " matched days in " & _
               Format$(m.MatchedRuns.Count, "#,##0") & " range(s)" & vbCrLf & _
           Format$(m.OpenDayCount, "#,##0") & " open days in " & _
               Format$(m.OpenRuns.Count, "#,##0") & " range(s)", _
           vbInformation, "Care Home matcher"
End Sub


Public Sub DumpLoadedRows()
    Dim m As clsCareHomeMatcher
    Dim ld As TLoadResult
    Dim n As Long

    Set m = New clsCareHomeMatcher
    ld = m.LoadOnly

    n = modCareHomeWriter.WriteArray( _
            modCareHomeWriter.LoadedRowsToArray(ld), _
            modCareHomeWriter.SheetFor(SH_LOADED))

    If n < 0 Then Exit Sub
    MsgBox Format$(ld.Count, "#,##0") & " row(s) written to '" & SH_LOADED & "'." & _
           vbCrLf & vbCrLf & _
           "Matched Days and Open Days are zero here - loading does not match.", _
           vbInformation, "Care Home - loaded rows"
End Sub


'===============================================================================
' Runs the same data under several rules and writes the counts side by side.
' Worth having: on this data, requiring AC Code changes the answer completely,
' so it should be easy to see that rather than discover it by accident.
'===============================================================================
Public Sub CompareCriteria()

    Dim m As clsCareHomeMatcher
    Dim out() As Variant
    Dim src As Variant
    Dim i As Long, nCfg As Long

    nCfg = 4
    ReDim out(1 To nCfg + 1, 1 To 6)
    out(1, 1) = "Criteria"
    out(1, 2) = "Rows"
    out(1, 3) = "Matched Days"
    out(1, 4) = "Matched Ranges"
    out(1, 5) = "Open Days"
    out(1, 6) = "Open Ranges"

    ' Read the source once and feed the same array to every run, so the rows
    ' being compared are identical.
    Set m = New clsCareHomeMatcher
    src = m.SourceArray

    For i = 1 To nCfg
        Set m = New clsCareHomeMatcher
        Select Case i
            Case 1
                m.Criteria.SetMinimal
            Case 2
                m.Criteria.SetMinimal
                m.Criteria.Enabled(chcAcCode) = True
            Case 3
                m.Criteria.SetDefaults
            Case 4
                m.Criteria.SetAll
        End Select

        m.Execute src

        out(i + 1, 1) = m.Criteria.Describe
        out(i + 1, 2) = m.LoadedRows.Count
        out(i + 1, 3) = m.MatchedDayCount
        out(i + 1, 4) = m.MatchedRuns.Count
        out(i + 1, 5) = m.OpenDayCount
        out(i + 1, 6) = m.OpenRuns.Count
    Next i

    modCareHomeWriter.WriteArray out, modCareHomeWriter.SheetFor(SH_COMPARE)

    MsgBox "Criteria comparison written to '" & SH_COMPARE & "'.", _
           vbInformation, "Care Home matcher"
End Sub


'===============================================================================
' Backward-compatible wrappers - same names and behaviour as before the classes
'===============================================================================
Public Function GetMatchedDates(Optional ByVal Source As Variant = Empty, _
                                Optional ByVal IncludeHeader As Boolean = True) As Variant
    Dim m As clsCareHomeMatcher
    Set m = New clsCareHomeMatcher
    m.Execute Source
    GetMatchedDates = m.MatchedArray(IncludeHeader)
End Function


Public Function GetOpenDates(Optional ByVal Source As Variant = Empty, _
                             Optional ByVal IncludeHeader As Boolean = True) As Variant
    Dim m As clsCareHomeMatcher
    Set m = New clsCareHomeMatcher
    m.Execute Source
    GetOpenDates = m.OpenArray(IncludeHeader)
End Function


Public Function GetRowSummary(Optional ByVal Source As Variant = Empty, _
                              Optional ByVal IncludeHeader As Boolean = True) As Variant
    Dim m As clsCareHomeMatcher
    Set m = New clsCareHomeMatcher
    m.Execute Source
    GetRowSummary = m.SummaryArray(IncludeHeader)
End Function


Public Function LoadSourceRows(Optional ByVal Source As Variant = Empty) As TLoadResult
    Dim m As clsCareHomeMatcher
    Set m = New clsCareHomeMatcher
    LoadSourceRows = m.LoadOnly(Source)
End Function


' All three results from a single run - cheaper than calling the three
' wrappers above, which each execute the match from scratch.
Public Sub GetCareHomeResults(ByRef MatchedDates As Variant, _
                              ByRef OpenDates As Variant, _
                              ByRef RowSummary As Variant, _
                              Optional ByVal Source As Variant = Empty, _
                              Optional ByVal IncludeHeader As Boolean = True)
    Dim m As clsCareHomeMatcher
    Set m = New clsCareHomeMatcher
    m.Execute Source
    MatchedDates = m.MatchedArray(IncludeHeader)
    OpenDates = m.OpenArray(IncludeHeader)
    RowSummary = m.SummaryArray(IncludeHeader)
End Sub
