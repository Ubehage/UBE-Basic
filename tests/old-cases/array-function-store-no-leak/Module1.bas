Attribute VB_Name = "Module1"
Option Explicit

Public Live As Long

Private Function Words(ByVal N As Long) As String()
  Dim T() As String
  ReDim T(0 To (N Mod 3))
  T(0) = String$(40, "w")
  Words = T
End Function

Private Function Values(ByVal N As Long) As Variant()
  Dim T() As Variant
  ReDim T(0 To 1)
  T(0) = "text" & CStr(N)
  Values = T
End Function

Private Function Items(ByVal N As Long) As Item()
  Dim T() As Item
  ReDim T(0 To 1)
  Set T(0) = New Item
  Items = T
End Function

Private Function Count(ByVal N As Long) As Long
  Dim Total As Long
  Dim It As Item

  On Error Resume Next
  Words(N)(N Mod 4) = String$(30, "x") & CStr(N)
  Total = Total + Err.Number
  Err.Clear
  Values(N)(N Mod 3) = String$(20, "v")
  Total = Total + Err.Number
  Err.Clear
  Set Values(N)(1) = New Item
  Total = Total + Err.Number
  Err.Clear
  Set Items(N)(N Mod 3) = New Item
  Total = Total + Err.Number
  Err.Clear
  Set It = New Item
  Set Items(N)(1) = It
  Total = Total + Err.Number + Live
  Err.Clear
  Mid$(Words(N)(N Mod 4), 2) = "abc"
  Total = Total + Err.Number
  Err.Clear
  Words(N)(0) = CLng("q")
  Total = Total + Err.Number
  Err.Clear
  Count = Total
End Function

Function Main() As Long
  Dim N As Long
  Dim Total As Long

  For N = 1 To 300000
    Total = Total + Count(N)
  Next N
  If ((Total = 9075000) And (Live = 0)) Then Main = 1
End Function
