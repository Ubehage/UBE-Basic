Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public FailInit As Boolean
Public Common As New Kid

Private Type Pair
  N As Long
  K As New Kid
End Type

Private Sub Report(ByVal Label As String)
  Console.WriteLine Label & " err " & Err.Number
  Err.Clear
End Sub

Private Sub TakeByVal(ByVal K As Kid)
  Console.WriteLine "  byval " & K.Name
End Sub

Private Sub TakeByRef(K As Kid)
  Console.WriteLine "  byref " & (K Is Nothing)
End Sub

Private Function Describe() As String
  Console.WriteLine "  describe"
  Describe = "described"
End Function

Private Sub NewLocal()
  Dim K As New Kid
  Console.WriteLine "newlocal start"
  K.Run
  Console.WriteLine "newlocal end"
End Sub

Private Sub NewUnused()
  Dim K As New Kid
  Console.WriteLine "newunused"
End Sub

Private Sub NewLifetime()
  Dim K As New Kid
  Dim P As Kid
  Dim A(1 To 2) As New Kid
  Dim B() As New Kid
  On Error Resume Next
  Console.WriteLine "is nothing " & (K Is Nothing)
  Set K = Nothing
  Console.WriteLine "after nothing"
  Console.WriteLine "name " & K.Name
  Set K = New Kid
  Console.WriteLine "typename " & TypeName(K)
  Set P = K
  Console.WriteLine "same " & (P Is K)
  Set K = Nothing
  Set P = Nothing
  Set P = K
  Console.WriteLine "set from new " & P.Name
  Set K = Nothing
  Set P = Nothing
  TakeByVal K
  Set K = Nothing
  TakeByRef K
  Set K = Nothing
  Console.WriteLine "array " & A(2).Name
  Console.WriteLine "array again " & A(2).Name & " " & (A(1) Is Nothing)
  Set A(2) = Nothing
  Set A(1) = Nothing
  ReDim B(1 To 2)
  Console.WriteLine "dynamic " & B(1).Name
  Erase B
  Console.WriteLine "erased"
  FailInit = True
  Console.WriteLine "fail " & K.Name
  Report "fail init"
  Console.WriteLine "after fail " & K.Name
  Set K = Nothing
  Console.WriteLine "typeof new " & (TypeOf K Is Kid)
  Set K = Nothing
  K.Name = "field"
  Console.WriteLine "field store " & K.Name
  Set K = Nothing
  Set K.Partner = New Kid
  Console.WriteLine "set field " & K.Partner.Name
  Set K = Nothing
  K.Name = Describe()
  Console.WriteLine "described " & K.Name
  Set K = Nothing
  Console.WriteLine "lifetime end"
End Sub

Private Sub Records()
  Dim R As Pair
  Dim C As Pair
  Dim A(1 To 2) As Pair
  Console.WriteLine "record start"
  R.N = 1
  Console.WriteLine "record name " & R.K.Name
  C = R
  Console.WriteLine "copy same " & (C.K Is R.K)
  Set C.K = Nothing
  Console.WriteLine "copy cleared"
  Console.WriteLine "array record " & A(2).K.Name
  A(1).K.Name = "stored"
  Console.WriteLine "array record store " & A(1).K.Name
  Set A(1).K = Nothing
  Set A(2).K = Nothing
  Set R.K = Nothing
  Console.WriteLine "record end"
End Sub

Private Sub Arrays()
  Dim A() As New Kid
  ReDim A(1 To 2)
  Console.WriteLine "a1 " & A(1).Name
  ReDim Preserve A(1 To 3)
  Console.WriteLine "a1 again " & A(1).Name & " a3 " & A(3).Name
  ReDim A(1 To 1) As New Kid
  Console.WriteLine "after redim"
  A(1).Run
  Erase A
  Console.WriteLine "arrays end"
End Sub

Sub Main()
  Console.Show
  Dim H As Holder
  On Error Resume Next
  Console.WriteLine "start " & Made
  NewUnused
  NewLocal
  NewLifetime
  Records
  Arrays
  Set H = New Holder
  Console.WriteLine "holder made"
  Console.WriteLine "holder inner " & H.Inner.Name
  Set H.Inner = Nothing
  Console.WriteLine "holder again " & H.Inner.Name
  Set H = Nothing
  Console.WriteLine "common " & Common.Name
  Console.WriteLine "end of main"
End Sub
