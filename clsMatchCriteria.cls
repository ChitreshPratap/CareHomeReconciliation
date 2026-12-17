VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsMatchCriteria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' What has to agree before two service days can offset each other.
'-------------------------------------------------------------------------------
' Service date and Unit Amount ALWAYS have to agree - those are the rule itself.
' Everything else is an optional restriction, switched on or off at run time
' rather than by editing constants.
'
' The criterion list is held once, in a table, and drives both the match key and
' the human-readable description. Previously those were two parallel If-chains
' that had to be kept in step by hand.
'
'   Dim c As clsMatchCriteria
'   Set c = New clsMatchCriteria          ' defaults: AC Code + Date + Amount on
'   c.Enabled(chcAcCode) = False
'   Debug.Print c.Describe
'===============================================================================

Private mOn(CHC_FIRST To CHC_LAST)   As Boolean
Private mName(CHC_FIRST To CHC_LAST) As String
Private mTag(CHC_FIRST To CHC_LAST)  As String


Private Sub Class_Initialize()
    InitTable
    SetDefaults
End Sub


' The single list of criteria. Name is what the user reads; Tag keeps the key
' components apart and must be unique.
Private Sub InitTable()
    mName(chcAcCode) = "AC Code":              mTag(chcAcCode) = "A"
    mName(chcTransDate) = "Date":              mTag(chcTransDate) = "N"
    mName(chcAmount) = "Amount":               mTag(chcAmount) = "M"
    mName(chcDesc1) = "Trans Description1":    mTag(chcDesc1) = "D"
    mName(chcRefCode) = "Reference Code":      mTag(chcRefCode) = "R"
    mName(chcExtRef) = "External Reference":   mTag(chcExtRef) = "X"
End Sub


' The value a given criterion contributes for one row.
Private Function FieldValue(ByRef r As TRow, ByVal which As CareHomeCriterion) As String
    Select Case which
        Case chcAcCode:     FieldValue = r.AC
        Case chcTransDate:  FieldValue = r.TransDate
        Case chcAmount:     FieldValue = Format$(Abs(r.Amt), "0.00####")
        Case chcDesc1:      FieldValue = r.Desc1
        Case chcRefCode:    FieldValue = r.Ref
        Case chcExtRef:     FieldValue = r.ExtRef
    End Select
End Function


'===============================================================================
' Configuration
'===============================================================================
Public Property Get Enabled(ByVal which As CareHomeCriterion) As Boolean
    Enabled = mOn(which)
End Property

Public Property Let Enabled(ByVal which As CareHomeCriterion, ByVal value As Boolean)
    mOn(which) = value
End Property


Public Property Get CriterionName(ByVal which As CareHomeCriterion) As String
    CriterionName = mName(which)
End Property


' Offsets booked within one account, same posting date, mirror-image amount.
Public Sub SetDefaults()
    mOn(chcAcCode) = True
    mOn(chcTransDate) = True
    mOn(chcAmount) = True
    mOn(chcDesc1) = False
    mOn(chcRefCode) = False
    mOn(chcExtRef) = False
End Sub


' Unit Amount and service date only - the loosest rule.
Public Sub SetMinimal()
    Dim i As Long
    For i = CHC_FIRST To CHC_LAST
        mOn(i) = False
    Next i
End Sub


Public Sub SetAll()
    Dim i As Long
    For i = CHC_FIRST To CHC_LAST
        mOn(i) = True
    Next i
End Sub


' A detached copy, so you can try a variant without disturbing the original.
Public Function Clone() As clsMatchCriteria
    Dim c As clsMatchCriteria, i As Long
    Set c = New clsMatchCriteria
    For i = CHC_FIRST To CHC_LAST
        c.Enabled(i) = mOn(i)
    Next i
    Set Clone = c
End Function


'===============================================================================
' Use
'===============================================================================

' The bucket prefix for a row: everything that must agree, except the date.
' Whatever appears here becomes a thing two days have to have in common.
Public Function KeyFor(ByRef r As TRow) As String
    Dim s As String, i As Long
    s = "U" & Format$(r.UnitAmt, "0.00####")
    For i = CHC_FIRST To CHC_LAST
        If mOn(i) Then s = s & "~" & mTag(i) & UCase$(FieldValue(r, i))
    Next i
    KeyFor = s
End Function


' Plain English, for message boxes, logs and the "Why Open" column.
Public Function Describe() As String
    Dim s As String, i As Long
    s = "Service date + Unit Amount"
    For i = CHC_FIRST To CHC_LAST
        If mOn(i) Then s = s & " + " & mName(i)
    Next i
    Describe = s
End Function


' How many optional restrictions are on. Zero means the loosest rule.
Public Property Get ActiveCount() As Long
    Dim i As Long, c As Long
    For i = CHC_FIRST To CHC_LAST
        If mOn(i) Then c = c + 1
    Next i
    ActiveCount = c
End Property
