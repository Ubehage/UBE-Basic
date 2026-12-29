Attribute VB_Name = "Strings"
' New Types, Enums and variables in a copy; InStr, whose calls the compiler changes by their number of arguments; an error in a copy.
Option Explicit

Private Enum Sides
    sdNone
    sdLeft
End Enum

Private Type Taken
    Side As Sides
    Units As Long
    Text As String
End Type

Private Last As Taken
Private Trims As Long                     ' (new)

' 0 is -1 here
Public Function InStr(ByVal Start As LongLong, String1 As String, String2 As String, Optional ByVal Compare As VbCompareMethod) As LongLong
Attribute InStr.UBE_NamedArgs = False
    InStr = PlaceOf(Start, StrPtr(String1), StrPtr(String2), Compare)
    If InStr = 0 Then InStr = -1
End Function

Public Function LTrim(Text As String) As String
Attribute LTrim.UBE_ArgNames = "String"
    Dim t As Taken
    Trims = Trims + 1
    t = Last
    Do While Mid$(Text, t.Units + 1, 1) = " "
        t.Units = t.Units + 1: t.Side = sdLeft
    Loop
    t.Text = Mid$(Text, t.Units + 1)
    LTrim = t.Text & "(" & t.Units & "," & t.Side & "," & Trims & ")"
End Function

Public Function Space(ByVal Number As LongLong) As String
    If Number > 9 Then Err.Raise 1234, "the copy", "too wide"
    Space = String$(Number, "_")
End Function
