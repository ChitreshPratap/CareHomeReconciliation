Attribute VB_Name = "Type_TLoadResult"
Option Explicit

' What LoadRows hands back: the records themselves plus how many there are.
' Rows is trimmed to exactly Count, so Count and UBound(Rows) always agree.
' When Count is 0 the Rows array is left unallocated - test Count first.
Public Type TLoadResult
    Rows()  As TRow
    Count   As Long
End Type


