Attribute VB_Name = "Program"
' Classes with VB6's marks of a default member, as VB6 writes them: Attribute M.VB_VarUserMemId = 0 after a field
' (Kid) and Attribute Value.VB_UserMemId = 0 in a Property Get (Box). Their members work through their names. Before
' 0.0.290 the field's mark was refused (= was expected here).
Option Explicit
Sub Main()
  Dim K As New Kid
  Dim B As New Box
  Console.Show
  K.M = 4
  K.P2(1) = 2
  B.Value = 7
  Set B.KK = New Box
  B.KK.Value = B.Value + 1
  Console.WriteLine K.M & " " & B.Value & " " & B.KK.M
End Sub
