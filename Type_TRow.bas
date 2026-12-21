Attribute VB_Name = "Type_TRow"
Option Explicit

' Public so that other modules (e.g. modCareHomeWriter) can read the records.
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
    qty         As Long
    Amt         As Double
    Sgn         As Integer
    dFrom       As Date
    dTo         As Date
    IsOK        As Boolean
    note        As String
    MatchedDays As Long
    OpenDays    As Long
End Type

