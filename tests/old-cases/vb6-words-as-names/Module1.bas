Attribute VB_Name = "Module1"
Option Explicit
Private Total As Long

Private Type Person
  Name As String
  Line As Long
End Type

Private Const Big& = 5
Private Const Half# = 1.5

Private Sub Kill(ByVal Text As String)
  Total = Total + Len(Text)
End Sub



Function Run() As Long
  Dim Line As String
  Dim Name(2) As String
  Dim P As Person
  Dim A As String
  Dim B As String

  Line = "ab"
  P.Name = "d"
  P.Line = 4
  A = "x"
  B = "y"
  Kill "abc"
  If (Line & Name(1) & P.Name <> "abd") Then Exit Function
  If (A & B <> "xy") Then Exit Function
  If ((P.Line + Big) <> 9) Then Exit Function
  If (Half <> 1.5) Then Exit Function
  If (Total <> 3) Then Exit Function
  Run = 1
End Function
Sub Main()
  Console.Show
  Console.WriteLine CStr(Run())
End Sub
