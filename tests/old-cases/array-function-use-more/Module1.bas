Attribute VB_Name = "Module1"
Option Explicit

Private Type Rec
  Name As String
  Values() As Long
End Type

Private Made As Long

Private Function Words() As String()
  Dim T(1 To 3) As String
  T(1) = "a": T(2) = "b": T(3) = "c"
  Words = T
End Function

Private Function Recs() As Rec()
  Dim T(1 To 2) As Rec
  T(1).Name = "first"
  ReDim T(1).Values(1 To 2)
  T(1).Values(2) = 12
  T(2).Name = "second"
  Recs = T
End Function

Private Function Mixed() As Variant()
  Dim T(1 To 2) As Variant
  T(1) = "text"
  T(2) = 41
  Mixed = T
End Function

Private Function Items(ByVal Count As Long) As Item()
  Dim T() As Item
  Dim I As Long
  ReDim T(1 To Count)
  For I = 1 To Count
    Set T(I) = New Item
    T(I).Name = "i" & CStr(I)
  Next I
  Items = T
End Function

Private Function Numbers(ByVal Count As Long) As Long()
  Dim T() As Long
  Dim I As Long
  Made = Made + 1
  If Count < 0 Then Err.Raise 5
  ReDim T(1 To Count)
  For I = 1 To Count
    T(I) = I
  Next I
  Numbers = T
End Function

Private Sub Bump(X As Long)
  X = X + 100
  Console.WriteLine "bump " & CStr(X)
End Sub

Sub Main()
  Dim O As Item
  Dim I As Long
  Dim N As Long
  Dim S As String

  Console.Show
  Console.WriteLine "join " & Join(Words(), ",")
  Console.WriteLine "variant " & Mixed()(1) & " " & CStr(Mixed()(2) + 1) & " " & TypeName(Mixed()(2))
  Bump (Numbers(3)(2))
  Set O = Items(2)(2)
  Console.WriteLine "kept " & O.Name
  N = 0
  For I = 1 To UBound(Numbers(4))
    N = N + Numbers(4)(I)
  Next I
  Console.WriteLine "loop " & CStr(N)
  Made = 0
  I = 0
  Do While Numbers(3)(3) > I
    I = I + 1
  Loop
  Console.WriteLine "while " & CStr(I) & " " & CStr(Made)
  Select Case Numbers(2)(2)
    Case 2
      Console.WriteLine "case two"
  End Select
  S = ""
  For I = 1 To 3
    S = S & Words()(I)
  Next I
  Console.WriteLine "words " & S
  On Error Resume Next
  N = 7
  N = Numbers(-1)(1)
  Console.WriteLine "raised " & CStr(Err.Number) & " " & CStr(N)
  Err.Clear
  Console.WriteLine "name " & Items(3)(5).Name
  Console.WriteLine "after " & CStr(Err.Number)
  Err.Clear
  On Error GoTo 0
  Set O = Nothing
  Console.WriteLine "done"
End Sub
