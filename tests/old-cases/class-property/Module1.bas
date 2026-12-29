Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Private mGlobal As Long

Public Property Get Global1() As Long
  Console.WriteLine "  get Global1"
  Global1 = mGlobal
End Property

Public Property Let Global1(ByVal Value As Long)
  Console.WriteLine "  let Global1 " & Value
  mGlobal = Value
End Property

Private Sub Bump(N As Long)
  N = N + 1
  Console.WriteLine "  bumped " & N
End Sub

Private Sub Report(ByVal Where As String)
  Console.WriteLine "  " & Where & " " & Err.Number
  Err.Clear
End Sub

Private Function Pick(X As Class1) As Class1
  Console.WriteLine "  pick"
  Set Pick = X
End Function

Private Function Side(ByVal N As Long) As Long
  Console.WriteLine "  side"
  Side = N
End Function

Sub Main()
  Console.Show
  Dim X As Class1
  Dim Y As Class1
  Dim V As Variant
  Dim N As Long
  Set X = New Class1
  Console.WriteLine "== get and let"
  X.Name = "first"
  Console.WriteLine "  " & X.Name
  X.Count = X.Count + 1
  Console.WriteLine "  " & X.Count
  Console.WriteLine "== order"
  Pick(X).Count = Side(5)
  Console.WriteLine "== byref"
  Bump X.Count
  Console.WriteLine "  " & X.Count
  Console.WriteLine "== set"
  Set X.Other = New Class1
  Set Y = X.Other
  Console.WriteLine "  " & Y.Name
  Set Y = Nothing
  Set X.Other = Nothing
  Console.WriteLine "  " & (X.Other Is Nothing)
  Console.WriteLine "== indexed"
  X.Item(2) = 7
  Console.WriteLine "  " & X.Item(2) & " " & X.Item(1)
  On Error Resume Next
  X.Item(5) = 1
  Report "Item(5) let"
  N = X.Item(0)
  Report "Item(0) get"
  X.Count = -1
  Report "Count -1"
  Console.WriteLine "  " & X.Count
  On Error GoTo 0
  Console.WriteLine "== exit property"
  Console.WriteLine "  " & X.Early
  Console.WriteLine "== variant"
  X.Thing = 5
  Console.WriteLine "  " & X.Thing
  Set X.Thing = New Class1
  Set V = X.Thing
  Console.WriteLine "  " & TypeName(V)
  Set V = Nothing
  X.Thing = Empty
  Console.WriteLine "== me"
  X.Show
  Console.WriteLine "  " & X.Name
  Console.WriteLine "== module"
  Global1 = 5
  Global1 = Global1 + 1
  Console.WriteLine "  " & Global1
  Console.WriteLine "== nothing"
  On Error Resume Next
  Y.Name = "z"
  Report "Nothing.Name ="
  Console.WriteLine "  " & Y.Name
  Report "Nothing.Name"
  On Error GoTo 0
  Console.WriteLine "end"
End Sub
