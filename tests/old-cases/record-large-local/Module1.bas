Attribute VB_Name = "Module1"
Option Explicit

Private Const COUNT As Long = 25000

Type Big
  Head As Long
  Name As String
  Values(1 To COUNT) As Long
  Tail As Integer
End Type

Private Calls As Long

Private Sub Fill(R As Big, ByVal Start As Long)
  Dim I As Long
  R.Head = Start
  R.Name = "big" & CStr(Start)
  For I = 1 To COUNT
    R.Values(I) = (Start + I)
  Next I
  R.Tail = 7
End Sub

Private Function Sum(R As Big) As Double
  Dim I As Long
  For I = 1 To COUNT
    Sum = (Sum + R.Values(I))
  Next I
End Function

Private Function Depth(ByVal Level As Long) As Double
  Dim R As Big
  Calls = (Calls + 1)
  'Every call starts with an empty record.
  If ((R.Head <> 0) Or (Len(R.Name) <> 0) Or (R.Values(COUNT) <> 0)) Then
    Depth = -1
    Exit Function
  End If
  Fill R, Level
  If (Level < 40) Then Depth = Depth(Level + 1)
  If (Depth < 0) Then Exit Function
  Depth = (Depth + Sum(R) + Len(R.Name))
End Function

Sub Main()
  Dim A As Big
  Dim B As Big
  Dim Pass As Long
  Dim Total As Double

  Console.Show
  Fill A, 10
  B = A
  A.Values(5) = -1
  A.Name = "changed"
  Console.WriteLine "copy " & CStr(B.Head) & " " & B.Name & " " & CStr(B.Values(5)) & " " & CStr(B.Values(COUNT)) & " " & CStr(B.Tail)
  Console.WriteLine "sum " & CStr(Sum(B))
  Console.WriteLine "depth " & CStr(Depth(1)) & " " & CStr(Calls)
  For Pass = 1 To 2000
    Total = Depth(39)
  Next Pass
  Console.WriteLine "rounds " & CStr(Total) & " " & CStr(Calls)
End Sub
