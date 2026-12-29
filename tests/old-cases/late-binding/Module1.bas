Attribute VB_Name = "Module1"
Option Explicit

Private Sub Report(ByVal Label As String)
  Console.WriteLine Label & " err " & Err.Number
  Err.Clear
End Sub

Private Sub TakeKid(ByVal K As Kid)
  Console.WriteLine "  takekid " & K.Name
End Sub

Private Sub TakeObject(ByVal O As Object)
  Console.WriteLine "  takeobject " & O.Name
End Sub

Private Sub SetNew(O As Object)
  Set O = New Other
End Sub

Private Function MakeObject() As Object
  Dim K As Kid
  Set K = New Kid
  K.Name = "made"
  Set MakeObject = K
End Function

Sub Main()
  Console.Show
  Dim O As Object
  Dim P As Object
  Dim K As Kid
  Dim T As Other
  Dim V As Variant
  Dim L As Long
  Dim S As String
  Dim D As Double

  On Error Resume Next
  Console.WriteLine "empty " & (O Is Nothing) & " " & TypeName(O) & " " & VarType(O)
  O.Run
  Report "nothing call"
  S = O.Name
  Report "nothing read"

  Set O = New Kid
  O.Name = "a"
  Console.WriteLine "name " & O.Name & " " & TypeName(O)
  O.Run
  O.Count = 5
  O.Add 1
  Console.WriteLine "count " & O.Count
  O.Add 1, 2
  Console.WriteLine "count " & O.Count
  Console.WriteLine "twice " & O.Twice(21) & " " & TypeName(O.Twice(21))
  Console.WriteLine "twice text " & O.Twice("4")
  L = O.Twice("x")
  Report "twice x"
  L = O.Twice(3000000000#)
  Report "twice big"
  Console.WriteLine "half " & O.Half(5)
  Console.WriteLine "greet " & O.Greet(12)
  L = 1
  O.Bump L
  Console.WriteLine "bump " & L
  O.Bump (L)
  Console.WriteLine "bump parens " & L
  L = 1
  O.BumpVariant L
  Console.WriteLine "bumpvariant " & L
  S = "s"
  O.Bump S
  Report "bump string " & S
  O.Value = 7
  Console.WriteLine "value " & O.Value
  O.Item(2) = "two"
  Console.WriteLine "item " & O.Item(2)
  Set O.Partner = New Kid
  O.Partner.Name = "partner"
  Console.WriteLine "partner " & O.Partner.Name & " " & O.Other.Name
  Set P = O.Make("made")
  Console.WriteLine "make " & P.Name & " " & TypeName(P)
  Console.WriteLine "chain " & O.Make("x").Twice(5)
  O.Thing = 5
  Console.WriteLine "thing " & O.Thing
  Set O.Thing = O.Partner
  Console.WriteLine "thing obj " & O.Thing.Name
  Console.WriteLine "upper " & O.NAME & " " & O.twice(1)

  O.Missing
  Report "missing sub"
  S = O.Missing
  Report "missing read"
  O.Missing = 1
  Report "missing write"
  O.Hidden
  Report "private"
  O.Run 1
  Report "too many"
  L = O.Twice()
  Report "too few"
  L = O.Twice
  Report "too few noparens"
  O.Twice 4
  Report "function as sub"
  L = O.Run
  Report "sub as value"
  O.Fail
  Report "raised"
  O.Name = New Kid
  Report "object into string"
  Set O.Name = New Kid
  Report "set string"
  Set O.Count = Nothing
  Report "set long"
  O.Partner = 5
  Report "let object property"

  Set K = O
  Report "kid from object " & K.Name
  Set T = O
  Report "other from object"
  TakeKid O
  Report "takekid"
  Set T = New Other
  TakeObject T
  Report "takeobject"
  Console.WriteLine "other twice " & T.Twice(2)
  Set O = T
  Console.WriteLine "object other " & O.Twice(2) & " " & TypeName(O)
  Set O = K
  SetNew O
  Console.WriteLine "setnew " & TypeName(O)
  Set P = MakeObject()
  Console.WriteLine "makeobject " & P.Name
  Console.WriteLine "is " & (P Is P) & " " & (P Is O)

  Set V = K
  Console.WriteLine "variant " & V.Name & " " & V.Twice(3)
  V.Name = "vv"
  Console.WriteLine "variant name " & K.Name
  V.Run
  V = 5
  S = V.Name
  Report "variant number"
  Set V = Nothing
  S = V.Name
  Report "variant nothing"
  V = Empty
  S = V.Name
  Report "variant empty"

  Set P = Nothing
  Set O = Nothing
  Console.WriteLine "end of main"
End Sub
