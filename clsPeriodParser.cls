VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPeriodParser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' Turns Trans Description2 + Quantity into a From date and a To date.
'-------------------------------------------------------------------------------
'   "16/01/2026 - 31/01/2026", Qty 16 -> 16 Jan .. 31 Jan   (range as written)
'   01/02/2026,                Qty 28 -> 01 Feb .. 28 Feb   (start + Qty - 1)
'   15/07/2026,                Qty  1 -> 15 Jul only        (start + Qty - 1)
'
' The last two are one rule, not two: start + Qty - 1 produces both a whole
' month and a single day without special-casing either.
'
' Has no knowledge of worksheets or matching, so it can be tested on its own:
'
'   Dim p As clsPeriodParser, f As Date, t As Date, note As String
'   Set p = New clsPeriodParser
'   Debug.Print p.Parse("23/07/2026 - 31/07/2026", 9, f, t, note), f, t, note
'===============================================================================

Private mRx       As Object
Private mDayFirst As Boolean


Private Sub Class_Initialize()
    mDayFirst = True
    Set mRx = CreateObject("VBScript.RegExp")
    mRx.Global = True
    mRx.IgnoreCase = True
    mRx.Pattern = "(\d{1,4})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})"
End Sub


' True: text dates read day-first, so 16/01/2026 is 16 January.
Public Property Get DayFirst() As Boolean
    DayFirst = mDayFirst
End Property

Public Property Let DayFirst(ByVal value As Boolean)
    mDayFirst = value
End Property


'===============================================================================
' Returns True when a From/To could be established. note always explains what
' was concluded, including on failure.
'===============================================================================
Public Function Parse(ByVal v As Variant, ByVal qty As Long, _
                      ByRef dFrom As Date, ByRef dTo As Date, _
                      ByRef note As String) As Boolean

    Dim s As String, mc As Object, d1 As Date, d2 As Date
    Dim nDays As Long

    note = vbNullString
    Parse = False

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
        Parse = True
        Exit Function
    End If

    s = Trim$(CStr(v))
    If Len(s) = 0 Then
        note = "TRANS DESCRIPTION2 IS BLANK"
        Exit Function
    End If

    Set mc = mRx.Execute(s)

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
        Parse = True
        Exit Function

    ElseIf mc.Count = 1 Then                    ' one token = start + Qty - 1
        If Not TokenToDate(mc(0), d1, note) Then Exit Function
        dFrom = d1
        dTo = DateAdd("d", qty - 1, d1)
        note = Trim$(note & " Single date + Qty")
        Parse = True
        Exit Function
    End If

    If ParseMonthText(s, qty, dFrom, dTo) Then
        note = "Month text + Qty"
        Parse = True
        Exit Function
    End If

    note = "COULD NOT READ PERIOD"
End Function


'-------------------------------------------------------------------------------
' "Feb-26" / "Feb 2026" held as text rather than as a date.
'-------------------------------------------------------------------------------
Private Function ParseMonthText(ByVal s As String, ByVal qty As Long, _
                                ByRef dFrom As Date, ByRef dTo As Date) As Boolean
    Dim parts() As String, nm As Long, yy As Long

    s = Replace(Replace(s, "/", "-"), " ", "-")
    parts = Split(s, "-")
    If UBound(parts) <> 1 Then Exit Function

    nm = MonthFromName(parts(0))
    If nm = 0 Then Exit Function
    If Not IsNumeric(parts(1)) Then Exit Function

    yy = CLng(parts(1))
    If yy < 100 Then yy = yy + 2000

    dFrom = DateSerial(yy, nm, 1)
    dTo = DateAdd("d", qty - 1, dFrom)
    ParseMonthText = True
End Function


'-------------------------------------------------------------------------------
Private Function TokenToDate(ByVal m As Object, ByRef d As Date, _
                             ByRef note As String) As Boolean
    Dim a As Long, b As Long, yy As Long, dd As Long, mm As Long, t As Long

    TokenToDate = False
    a = CLng(m.SubMatches(0))
    b = CLng(m.SubMatches(1))
    yy = CLng(m.SubMatches(2))
    If yy < 100 Then yy = yy + 2000

    If mDayFirst Then
        dd = a: mm = b
    Else
        dd = b: mm = a
    End If

    If mm > 12 Then
        If dd <= 12 Then
            t = dd: dd = mm: mm = t             ' clearly the other way round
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


'-------------------------------------------------------------------------------
Private Function MonthFromName(ByVal s As String) As Long
    Dim i As Long
    s = LCase$(Left$(Trim$(s), 3))
    For i = 1 To 12
        If LCase$(Format$(DateSerial(2000, i, 1), "mmm")) = s Then
            MonthFromName = i
            Exit Function
        End If
    Next i
End Function
