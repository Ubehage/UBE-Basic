Attribute VB_Name = "Module1"
Option Explicit

Private Type Holder
  Thing As Object
  Count As Long
End Type

Private Kept As Object

Private Sub Report(ByVal Label As String)
  Console.WriteLine Label & " err " & Err.Number
  Err.Clear
End Sub

Private Sub TakeKid(ByVal K As Kid)
  If (K Is Nothing) Then
    Console.WriteLine "  takekid nothing"
  Else
    Console.WriteLine "  takekid " & K.Name
  End If
End Sub

Private Sub TakeObject(ByVal O As Object)
  Console.WriteLine "  takeobject " & TypeName(O)
End Sub

Private Sub SetNew(O As Object)
  Set O = New Other
End Sub

Private Function GiveOther() As Object
  Dim T As Other
  Set T = New Other
  T.Name = "given"
  Set GiveOther = T
End Function

Private Function GiveKid(ByVal Name As String) As Object
  Dim K As Kid
  Set K = New Kid
  K.Name = Name
  Set GiveKid = K
End Function

Private Function Pick(A() As Object, ByVal Index As Long) As Object
  Set Pick = A(Index)
End Function

Sub Main()
  Console.Show
  Dim O As Object
  Dim P As Object
  Dim K As Kid
  Dim T As Other
  Dim V As Variant
  Dim A(1 To 2) As Object
  Dim D() As Object
  Dim H As Holder
  Dim Copy As Holder

  On Error Resume Next
  Console.WriteLine "start " & (O Is Nothing) & " " & TypeName(O) & " " & (Kept Is Nothing)
  Set K = New Kid
  K.Name = "k"
  Set O = K
  Console.WriteLine "kid " & TypeName(O) & " " & (O Is K) & " " & (K Is O)
  Set T = O
  Report "other from kid " & (T Is Nothing)
  Set O = New Other
  Console.WriteLine "other " & TypeName(O) & " " & TypeName(K)
  Set T = O
  Report "other from other " & (T Is O)
  Set K = O
  Report "kid from other " & K.Name
  Set O = Nothing
  Console.WriteLine "nothing " & TypeName(O)
  Set T = Nothing
  Set K = GiveOther()
  Report "kid from function " & K.Name
  Set K = GiveKid("g")
  Report "kid from function " & K.Name
  Set A(1) = K
  Set A(2) = New Other
  Console.WriteLine "array " & TypeName(A(1)) & " " & TypeName(A(2)) & " " & (A(1) Is K)
  Set K = A(2)
  Report "kid from element " & K.Name
  Set K = Pick(A, 1)
  Report "kid from pick " & K.Name
  ReDim D(0 To 1)
  Set D(0) = A(2)
  Set D(1) = D(0)
  Console.WriteLine "dynamic " & TypeName(D(0)) & " " & (D(1) Is A(2))
  Erase A
  Console.WriteLine "erased"
  Erase D
  Console.WriteLine "erased dynamic"
  Set H.Thing = New Other
  H.Count = 1
  Copy = H
  Console.WriteLine "record " & TypeName(H.Thing) & " " & (Copy.Thing Is H.Thing)
  Set Copy.Thing = Nothing
  Set H.Thing = Nothing
  Console.WriteLine "record emptied"
  Set O = K
  Set V = O
  Console.WriteLine "variant " & VarType(V) & " " & TypeName(V) & " " & IsObject(V)
  Set P = V
  Console.WriteLine "from variant " & (P Is K)
  V = 5
  Set P = V
  Report "from number " & (P Is K)
  Set O = Nothing
  TakeKid O
  Report "takekid nothing"
  TakeKid P
  Report "takekid kid"
  Set O = New Other
  TakeKid O
  Report "takekid other"
  TakeObject K
  TakeObject O
  TakeObject Nothing
  SetNew P
  Set O = New Kid
  KidRef O
  Report "kidref " & TypeName(O)
  Set O = New Other
  KidRef O
  Report "kidref other " & TypeName(O)
  Console.WriteLine "setnew " & TypeName(P) & " " & TypeName(K)
  Set K.Thing = New Other
  Console.WriteLine "field " & TypeName(K.Thing)
  Set K.Thing = K
  Console.WriteLine "field self " & (K.Thing Is K)
  Set K.Thing = Nothing
  Set Kept = K
  Console.WriteLine "shared " & TypeName(Kept) & " " & (Kept Is O)
  Set Kept = Nothing
  Set O = Nothing
  Set P = Nothing
  Console.WriteLine "end of main"
End Sub
Private Sub KidRef(K As Kid)
  Console.WriteLine "  kidref " & TypeName(K)
  Set K = New Kid
  K.Name = "fromref"
End Sub
