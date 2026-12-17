Attribute VB_Name = "modCareHomeShared"
Option Explicit

'===============================================================================
' Care Home - shared types and small utilities
'-------------------------------------------------------------------------------
' Public user-defined types have to live in a standard module: a class module
' cannot declare one. That is the only reason this file exists. Everything here
' is data or a pure helper - no business rules.
'
' SOLUTION MAP
'   modCareHomeShared   types, the criterion list, pure helpers   (this file)
'   clsMatchCriteria    what must agree before two days offset
'   clsPeriodParser     Trans Description2 + Quantity -> From/To
'   clsCareHomeMatcher  the engine: load -> match -> collapse -> arrays
'   modCareHomeWriter   putting arrays onto worksheets
'   modCareHomeRun      entry points and examples
'===============================================================================

' Add a criterion here, in clsMatchCriteria.InitTable and in
' clsMatchCriteria.FieldValue - three lines, one concept.
Public Enum CareHomeCriterion
    chcAcCode = 1
    chcTransDate = 2
    chcAmount = 3
    chcDesc1 = 4
    chcRefCode = 5
    chcExtRef = 6
End Enum

Public Const CHC_FIRST As Long = 1
Public Const CHC_LAST  As Long = 6

Public Const KEY_SEP As String = "|"


'------------------------------- Column layout ---------------------------------
' Which column holds what. Change an instance of this rather than editing code
' when the extract arrives in a different shape.
Public Type TColumns
    DateCol   As Long
    AcCode    As Long
    RefCode   As Long
    TransType As Long
    ExtRef    As Long
    Desc1     As Long
    Desc2     As Long
    UnitAmt   As Long
    Qty       As Long
    Amount    As Long
    LastCol   As Long          ' widest column the loader needs
End Type


'--------------------------------- Records -------------------------------------
' One parsed source row.
Public Type TRow
    SrcRow      As Long
    TransDate   As String
    AC          As String
    Ref         As String
    TType       As String
    ExtRef      As String
    Desc1       As String
    Desc2       As String
    UnitAmt     As Double
    Qty         As Long
    Amt         As Double
    Sgn         As Integer
    DFrom       As Date
    DTo         As Date
    IsOK        As Boolean
    Note        As String
    MatchedDays As Long
    OpenDays    As Long
End Type

' Rows is trimmed to exactly Count, so Count and UBound(Rows) always agree.
' When Count is 0 the array is left unallocated - test Count before indexing.
Public Type TLoadResult
    Rows()  As TRow
    Count   As Long
End Type

' One service day belonging to one source row.
Public Type TDay
    Prefix  As String
    UnitAmt As Double
    Dt      As Long
    RowA    As Long
    RowB    As Long
    Sgn     As Integer
End Type

' A run of consecutive days sharing one identity - i.e. one output line.
Public Type TRun
    Prefix  As String
    UnitAmt As Double
    DtFrom  As Long
    DtTo    As Long
    Days    As Long
    RowA    As Long
    RowB    As Long
    Sgn     As Integer
End Type

Public Type TRunList
    Runs()  As TRun
    Count   As Long
End Type


'===============================================================================
' Factory
'===============================================================================
Public Function DefaultColumns() As TColumns
    With DefaultColumns
        .DateCol = 1       ' A  Date
        .AcCode = 2        ' B  AC Code
        .RefCode = 3       ' C  Reference Code
        .TransType = 4     ' D  Trans Type
        .ExtRef = 5        ' E  External Reference
        .Desc1 = 6         ' F  Trans Description1
        .Desc2 = 7         ' G  Trans Description2
        .UnitAmt = 8       ' H  Unit Amount
        .Qty = 9           ' I  Quantity
        .Amount = 10       ' J  Amount
        .LastCol = 10
    End With
End Function


'===============================================================================
' Pure helpers - no state, no Excel object model beyond Range in ValAsText
'===============================================================================
Public Function MinL(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinL = a Else MinL = b
End Function


Public Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function


Public Function Nz(ByVal v As Variant) As Double
    If IsNumeric(v) Then Nz = CDbl(v) Else Nz = 0
End Function


' Readable text for a source value, independent of column width and locale.
Public Function ValAsText(ByVal v As Variant) As String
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


' How many dimensions an array has. The only way to ask in VBA is to probe.
Public Function DimCount(ByVal a As Variant) As Long
    Dim i As Long, t As Long
    On Error GoTo Done
    For i = 1 To 60
        t = LBound(a, i)
        DimCount = i
    Next i
Done:
    On Error GoTo 0
End Function


' Sorts positions, not records: swapping a Long is cheap, swapping a
' user-defined type copies the whole thing.
Public Sub QuickSortIdx(ByRef ky() As String, ByRef idx() As Long, _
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
