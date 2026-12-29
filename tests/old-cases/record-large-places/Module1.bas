Attribute VB_Name = "Module1"
Option Explicit

Private Const COUNT As Long = 40000

Type Block
  Id As Long
  Text As String
  Data(1 To COUNT) As Integer
End Type

Type Plain
  Id As Long
  Data(1 To COUNT) As Integer
End Type

Type Holder
  First As Block
  Second As Block
  Count As Long
End Type

Private Kept As Block
Private Many() As Block

Private Function Check(B As Block) As String
  Check = CStr(B.Id) & "/" & B.Text & "/" & CStr(B.Data(1)) & "/" & CStr(B.Data(COUNT))
End Function

Private Sub Local3()
  Dim L(1 To 3) As Block
  Dim I As Long
  For I = 1 To 3
    L(I).Id = I
    L(I).Text = String$(I, "x")
    L(I).Data(COUNT) = (I * 100)
  Next I
  Console.WriteLine "local " & Check(L(1)) & " " & Check(L(3))
End Sub

Sub Main()
  Dim H As Holder
  Dim I As Long
  Dim P As Plain

  Console.Show
  Kept.Id = 1
  Kept.Text = "kept"
  Kept.Data(COUNT) = 9
  Console.WriteLine "module " & Check(Kept) & " " & CStr(Len(P))
  ReDim Many(1 To 2)
  Many(2) = Kept
  Many(2).Data(1) = 3
  ReDim Preserve Many(1 To 4)
  Many(4).Text = "four"
  Console.WriteLine "array " & Check(Many(1)) & " " & Check(Many(2)) & " " & Check(Many(4))
  H.Second = Many(2)
  H.Count = 2
  H.First.Data(COUNT) = -5
  Console.WriteLine "member " & Check(H.First) & " " & Check(H.Second) & " " & CStr(H.Count)
  For I = 1 To 200
    Local3
  Next I
  Erase Many
  Console.WriteLine "erased " & CStr(Kept.Id)
End Sub
