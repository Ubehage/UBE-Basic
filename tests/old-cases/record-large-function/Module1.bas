Attribute VB_Name = "Module1"
Option Explicit

Private Const COUNT As Long = 250000

Type Huge
  Name As String
  Values(1 To COUNT) As Long
End Type

Private Function Make(ByVal Start As Long) As Huge
  Make.Name = "made" & CStr(Start)
  Make.Values(1) = Start
  Make.Values(COUNT) = (Start * 2)
End Function

Private Function Twice(ByVal Start As Long) As Long
  Dim H As Huge
  H = Make(Start)
  Twice = (H.Values(COUNT) + Make(Start + 1).Values(1) + Len(Make(Start).Name))
End Function

Sub Main()
  Dim H As Huge
  Dim I As Long
  Dim Total As Double

  Console.Show
  H = Make(5)
  Console.WriteLine H.Name & " " & CStr(H.Values(1)) & " " & CStr(H.Values(2)) & " " & CStr(H.Values(COUNT))
  Console.WriteLine Make(7).Name & " " & CStr(Make(8).Values(COUNT))
  For I = 1 To 300
    Total = (Total + Twice(I))
    H = Make(I)
  Next I
  Console.WriteLine CStr(Total) & " " & H.Name
End Sub
