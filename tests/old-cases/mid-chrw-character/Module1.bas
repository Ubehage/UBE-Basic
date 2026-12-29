Attribute VB_Name = "Module1"
Option Explicit

Type Holder
  Text As String
End Type

Private Function Codes(ByVal S As String) As String
  Dim I As Long
  For I = 1 To Len(S)
    Codes = Codes & " " & CStr(AscW(Mid$(S, I, 1)) And 65535)
  Next I
End Function

Private Function Placed(ByVal S As String, ByVal I As Double, ByVal C As Double, ByVal Form As Long) As String
  Dim L As Long
  On Error GoTo Failed
  L = -1
  Select Case Form
    Case 1
      Mid$(S, I, 1) = ChrW$(C)
    Case 2
      Mid$(S, I) = ChrW$(C)
    Case 3
      Mid$(S, I, 0) = ChrW$(C)
    Case 4
      Mid$(S, I, 3) = ChrW$(C)
    Case 5
      Mid$(S, I, L) = ChrW$(C)
    Case 6
      Mid(S, I, 1) = ChrW(C)
  End Select
  Placed = Codes(S)
  Exit Function
Failed:
  Placed = " error " & CStr(Err.Number) & Codes(S)
End Function

Sub Main()
  Dim Form As Long
  Dim I As Long
  Dim Line As String
  Dim V As Variant
  Dim A(1 To 2) As String
  Dim H As Holder
  Dim S As String
  Dim C As Long

  Console.Show
  For Form = 1 To 6
    Line = CStr(Form) & ":"
    For I = 0 To 4
      Line = Line & " |" & Placed("abc", I, 66, Form)
    Next I
    Console.WriteLine Line
  Next Form
  Console.WriteLine "codes:" & Placed("abc", 2, -1, 1) & " |" & Placed("abc", 2, -32768, 1) & " |" & Placed("abc", 2, 65535, 1) & " |" & Placed("abc", 2, 50000, 1)
  Console.WriteLine "bad codes:" & Placed("abc", 2, 65536, 1) & " |" & Placed("abc", 2, -32769, 1) & " |" & Placed("abc", 2, 1E+30, 1)
  Console.WriteLine "order:" & Placed("abc", 1E+30, 70000, 1) & " |" & Placed("abc", 1E+30, 66, 1) & " |" & Placed("abc", 9, 70000, 1)
  Console.WriteLine "empty:" & Placed("", 1, 66, 1) & " |" & Placed("", 0, 66, 2)
  Console.WriteLine "double:" & Placed("abcd", 2.5, 66, 1) & " |" & Placed("abcd", 3.5, 66.5, 1)
  V = "abc"
  Mid$(V, 2, 1) = ChrW$(88)
  A(2) = "abc"
  Mid$(A(2), 3, 1) = ChrW$(89)
  H.Text = "abc"
  Mid$(H.Text, 1, 1) = ChrW$(90)
  Console.WriteLine "places: " & V & " " & A(2) & " " & H.Text
  S = String$(5, "-")
  For C = 1 To 5
    Mid$(S, C, 1) = ChrW$(64 + C)
  Next C
  Console.WriteLine "loop: " & S
End Sub
