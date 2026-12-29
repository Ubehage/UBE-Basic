Attribute VB_Name = "Module1"
Option Explicit

Public Type Pair
  A As Long
  B As String
End Type

Private Trace As String
Private Kept() As Long

Private Function Note(ByVal Text As String, ByVal Value As Long) As Long
  Trace = Trace & Text
  Note = Value
End Function

Private Function Numbers(ByVal N As Long) As Long()
  Dim T() As Long
  Trace = Trace & "F"
  ReDim T(1 To 3)
  T(1) = 10: T(2) = 20: T(3) = 30
  Numbers = T
End Function

Private Function Words() As String()
  Dim T() As String
  ReDim T(0 To 1)
  T(0) = "a": T(1) = "b"
  Words = T
End Function

Private Function Values() As Variant()
  Dim T() As Variant
  ReDim T(0 To 1)
  Values = T
End Function

Private Function Items() As Item()
  Dim T() As Item
  ReDim T(0 To 1)
  Set T(0) = New Item
  T(0).Name = "zero"
  Items = T
End Function

Private Function Pairs() As Pair()
  Dim T() As Pair
  ReDim T(0 To 1)
  Pairs = T
End Function

Private Function Fails() As Long()
  Trace = Trace & "X"
  Err.Raise 5
End Function

Sub Main()
  Dim It As Item
  Dim P As Pair
  Console.Show
  On Error Resume Next
  Trace = ""
  Numbers(Note("n", 1))(Note("i", 2)) = Note("v", 5)
  Console.WriteLine "1 order " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(Note("n", 1))(Note("i", 9)) = Note("v", 5)
  Console.WriteLine "2 out of range " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(1)(2) = "x"
  Console.WriteLine "3 mismatch " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(1)(2) = Note("v", 1) \ 0
  Console.WriteLine "4 value fails " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(1)(Note("i", 1) \ 0) = Note("v", 1)
  Console.WriteLine "5 index fails " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Fails()(1) = Note("v", 1)
  Console.WriteLine "6 call fails " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Let Numbers(1)(3) = 7
  Console.WriteLine "7 let " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Words()(1) = "changed"
  Console.WriteLine "8 string err " & CStr(Err.Number)
  Err.Clear
  Values()(0) = "text"
  Console.WriteLine "9 variant err " & CStr(Err.Number)
  Err.Clear
  Set Values()(1) = New Item
  Console.WriteLine "10 variant set err " & CStr(Err.Number)
  Err.Clear
  Set It = New Item
  It.Name = "new"
  Set Items()(1) = It
  Console.WriteLine "11 object set err " & CStr(Err.Number)
  Err.Clear
  Set It = Nothing
  Console.WriteLine "11b after release"
  Set Items()(0) = Nothing
  Console.WriteLine "12 set nothing err " & CStr(Err.Number)
  Err.Clear
  Set It = New Item
  It.Name = "kept"
  Set Items()(1) = It
  Console.WriteLine "13 kept err " & CStr(Err.Number) & " " & It.Name
  Err.Clear
  Err.Clear
  Mid$(Words()(0), 1, 1) = "z"
  Console.WriteLine "15 mid err " & CStr(Err.Number)
  Err.Clear
  Numbers(1)(1, 2) = 3
  Console.WriteLine "16 two indexes err " & CStr(Err.Number)
  Err.Clear
  Console.WriteLine "done"
End Sub
