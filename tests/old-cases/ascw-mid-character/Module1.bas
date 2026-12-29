Attribute VB_Name = "Module1"
Option Explicit

Private Function Word() As String
  Word = "Name" & ChrW$(50000)
End Function

Private Function Code(ByVal S As String, ByVal I As Long, ByVal Form As Long) As String
  Dim L As Long
  On Error GoTo Failed
  L = 3
  Select Case Form
    Case 1
      Code = CStr(AscW(Mid$(S, I, 1)))
    Case 2
      Code = CStr(AscW(Mid$(S, I)))
    Case 3
      Code = CStr(AscW(Mid$(S, I, 3)))
    Case 4
      Code = CStr(AscW(Mid$(S, I, 0)))
    Case 5
      Code = CStr(AscW(Mid$(S, I, L)))
    Case 6
      Code = CStr(AscW(Mid$(S & "xy", I, 1)))
    Case 7
      Code = CStr(AscW(Mid$(Word(), I, 1)))
  End Select
  Exit Function
Failed:
  Code = "error " & CStr(Err.Number)
End Function

Sub Main()
  Dim S As String
  Dim I As Long
  Dim Form As Long
  Dim Line As String
  Dim D As Double
  Dim Sum As Long

  Console.Show
  S = "Ab" & ChrW$(233) & ChrW$(65535) & ChrW$(32768)
  For Form = 1 To 7
    Line = CStr(Form) & ":"
    For I = -1 To 8
      Line = Line & " " & Code(S, I, Form)
    Next I
    Console.WriteLine Line
  Next Form
  Console.WriteLine "empty: " & Code("", 1, 1) & " " & Code("", 0, 2)
  D = 2.5
  Console.WriteLine "double: " & CStr(AscW(Mid$(S, D, 1))) & " " & CStr(AscW(Mid$(S, 3.5, 1)))
  For I = 1 To Len(S)
    Sum = (Sum + AscW(Mid$(S, I, 1)))
  Next I
  Console.WriteLine "sum: " & CStr(Sum)
  Console.WriteLine "start: " & CStr(AscW(Mid$("xyz", 2))) & " " & CStr(AscW(Mid$(Word(), 5, 1)))
End Sub
