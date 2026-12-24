Attribute VB_Name = "Module1"
Option Explicit

'Sets V to an object of another class.
Private Sub SetOther(V As Variant)
  On Error Resume Next
  Set V = New Other
  Console.WriteLine "  not here " & VarType(V)
End Sub

'Sets V to an object of the class Kid, named Name.
Private Sub SetKid(V As Variant, ByVal Name As String)
  On Error Resume Next
  Dim K As Kid
  Set K = New Kid
  K.Name = Name
  Set V = K
  Console.WriteLine "  set " & TypeName(V)
End Sub

'Sets V to an object of another class, and back to one of its own.
Private Sub OtherThenKid(V As Variant)
  Dim K As Kid
  On Error GoTo Failed
  Set V = New Other
  Console.WriteLine "  not here"
Failed:
  Console.WriteLine "  error " & Err.Number & " " & TypeName(V)
  Set K = New Kid
  K.Name = "back"
  Set V = K
End Sub

Sub Main()
  Console.Show
  Dim K As Kid
  Dim Kids(1 To 2) As Kid
  Dim Thing As Other

  Set K = New Kid
  K.Name = "k"
  SetOther K
  Console.WriteLine "after " & K.Name & " " & Err.Number
  OtherThenKid K
  Console.WriteLine "after " & K.Name
  SetKid Kids(2), "two"
  Console.WriteLine "element " & Kids(2).Name
  SetKid Thing, "x"
  Console.WriteLine "other " & (Thing Is Nothing) & " " & Err.Number
  Console.WriteLine "end"
End Sub
