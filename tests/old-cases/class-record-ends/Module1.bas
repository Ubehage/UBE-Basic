Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Private Type Pair
  First As Class1
  Text As String
  Second As Class1
End Type

Private Type Outer
  Inner As Pair
  Last As Class1
End Type

Private Type Small
  Only As Class1
End Type

Private Kept(1 To 2) As Pair

Private Function Make(ByVal Name As String) As Class1
  Set Make = New Class1
  Make.Name = Name
End Function

Private Sub Mixed()
  Dim X As Class1
  Dim A As Pair
  Dim Y As Class1
  Dim S As Small
  Set X = Make("x")
  Set A.First = Make("a")
  Set Y = Make("y")
  Set S.Only = Make("s")
End Sub

Private Sub Sizes()
  Dim S As Small
  Dim P As Pair
  Dim O As Outer
  Dim T As Small
  Set S.Only = Make("s")
  Set P.First = Make("p")
  Set O.Last = Make("o")
  Set T.Only = Make("t")
End Sub

Private Sub Fails()
  Dim P As Pair
  Dim D() As Pair
  Set P.First = Make("f1")
  P.Text = "text"
  ReDim D(1 To 2)
  Set D(2).Second = Make("f2")
  Err.Raise 5
End Sub

Private Function MakeFailing() As Pair
  Set MakeFailing.First = Make("mf")
  Err.Raise 6
End Function

Private Sub Keeps()
  Static P As Pair
  If (P.First Is Nothing) Then Set P.First = Make("static")
End Sub

Private Function DropKept() As String
  Set Kept(1).First = Nothing
  DropKept = "late"
End Function

Private Sub CallsFailing()
  Dim P As Pair
  On Error Resume Next
  P = MakeFailing()
  Console.WriteLine "  " & Err.Number & " " & (P.First Is Nothing)
  On Error GoTo 0
  Console.WriteLine "calls failing end"
End Sub

Sub Main()
  Console.Show
  Dim Local1 As Pair
  Console.WriteLine "== mixed"
  Mixed
  Console.WriteLine "== sizes"
  Sizes
  Console.WriteLine "== raise"
  On Error Resume Next
  Fails
  Console.WriteLine "  " & Err.Number
  Err.Clear
  On Error GoTo 0
  Console.WriteLine "== function fails"
  CallsFailing
  Console.WriteLine "== static"
  Keeps
  Keeps
  Console.WriteLine "== value lets go"
  Set Kept(1).First = Make("k1")
  On Error Resume Next
  Kept(1).First.Name = DropKept()
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Set Local1.First = Make("l1")
  Set Kept(2).First = Local1.First
  Set Local1.First = Nothing
  Kept(2).First.Name = DropKept() & Kept(2).First.Name
  Console.WriteLine "  " & Err.Number & " " & Kept(2).First.Name
  On Error GoTo 0
  Console.WriteLine "main end"
End Sub
