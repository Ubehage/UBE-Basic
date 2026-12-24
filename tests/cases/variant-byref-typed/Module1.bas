Attribute VB_Name = "Module1"
Option Explicit

Public Type Pair
  Count As Long
  Label As String
End Type

Public G As Long

Private Sub Show(V As Variant)
  On Error Resume Next
  Console.WriteLine "  in " & VarType(V) & " " & TypeName(V) & " [" & V & "]"
End Sub

Private Sub Store(V As Variant, ByVal X As Variant)
  On Error Resume Next
  V = X
  Console.WriteLine "  store " & Err.Number & " " & VarType(V)
  Console.WriteLine "  now [" & V & "]"
End Sub

Private Sub StoreQuiet(V As Variant, ByVal X As Variant)
  On Error Resume Next
  V = X
  Console.WriteLine "  quiet " & VarType(V)
End Sub

Private Sub StoreNoTrap(V As Variant, ByVal X As Variant)
  On Error Resume Next
  V = X
  Console.WriteLine "  not here"
End Sub

Private Sub AddOne(V As Variant)
  On Error Resume Next
  V = V + 1
End Sub

Private Sub Twice(V As Variant)
  On Error Resume Next
  Console.WriteLine "  twice " & VarType(V)
  AddOne V
  AddOne V
End Sub

Private Sub Append(V As Variant)
  On Error Resume Next
  V = V & "x"
End Sub

Private Sub Copy(V As Variant)
  On Error Resume Next
  Dim W As Variant
  W = V
  W = "w"
  Console.WriteLine "  copy " & VarType(W) & " " & VarType(V) & " [" & V & "]"
End Sub

Private Sub Alias(V As Variant)
  On Error Resume Next
  G = 99
  Console.WriteLine "  alias [" & V & "]"
  V = 5
  Console.WriteLine "  alias G " & G
End Sub

Private Sub ByValue(ByVal V As Variant)
  On Error Resume Next
  V = 77
End Sub

Private Sub PassOn(X As Long)
  On Error Resume Next
  AddOne X
End Sub

Private Function Back(V As Variant) As Long
  On Error Resume Next
  V = 8
  Back = 1
End Function

Private Sub Opt(Optional V As Variant)
  On Error Resume Next
  If Not IsMissing(V) Then V = 9
End Sub

Private Sub LetFive(V As Variant)
  On Error Resume Next
  V = 5
  Console.WriteLine "  let " & Err.Number & " " & VarType(V)
End Sub

Private Sub SetKid(V As Variant)
  On Error Resume Next
  Dim K As Kid
  Set K = New Kid
  K.Name = "new"
  Set V = K
  Console.WriteLine "  set kid " & VarType(V) & " " & TypeName(V)
End Sub

Private Sub SetObject(V As Variant)
  On Error Resume Next
  Set V = New Kid
  Console.WriteLine "  set object " & Err.Number & " " & VarType(V)
End Sub

Private Sub SetNothing(V As Variant)
  On Error Resume Next
  Set V = Nothing
  Console.WriteLine "  set nothing " & Err.Number & " " & VarType(V)
End Sub

Private Sub MidOne(V As Variant, ByVal Letter As String)
  On Error Resume Next
  Mid(V, 1, 1) = Letter
  Console.WriteLine "  mid " & Err.Number & " " & VarType(V)
End Sub

Private Sub Counted(V As Variant)
  On Error Resume Next
  Static Calls As Long
  Calls = (Calls + 1)
  V = Calls
End Sub

Sub Main()
  Console.Show
  Dim L As Long
  Dim I As Integer
  Dim S As String
  Dim D As Double
  Dim B As Boolean
  Dim Y As Byte
  Dim C As Currency
  Dim T As Date
  Dim A(1 To 3) As Long
  Dim N(1 To 2) As String
  Dim R() As Long
  Dim P As Pair
  Dim K As Kid
  Dim O As Other
  Dim V As Variant
  Dim E As Long
  Dim Index As Long

  Console.WriteLine "long"
  L = 5
  Show L
  AddOne L
  Console.WriteLine "after " & L
  Store L, "7"
  Console.WriteLine "after " & L
  Store L, "abc"
  Console.WriteLine "after " & L
  Store L, 3000000000#
  Console.WriteLine "after " & L
  Store L, 2.5
  Console.WriteLine "after " & L
  Store L, 3.5
  Console.WriteLine "after " & L
  Store L, Null
  Console.WriteLine "after " & L
  Store L, Empty
  Console.WriteLine "after " & L
  Store L, True
  Console.WriteLine "after " & L
  L = 1
  Twice L
  Console.WriteLine "twice " & L
  Copy L
  ByValue L
  Console.WriteLine "byval " & L
  AddOne (L)
  Console.WriteLine "parens " & L
  Call AddOne(L)
  Console.WriteLine "call " & L
  PassOn L
  Console.WriteLine "passon " & L
  E = Back(L)
  Console.WriteLine "back " & L & " " & E
  Opt L
  Console.WriteLine "optional " & L
  Opt
  SetObject L
  Console.WriteLine "after " & L
  SetNothing L
  Console.WriteLine "after " & L
  L = 456
  MidOne L, "9"
  Console.WriteLine "after " & L
  G = 1
  AddOne G
  Console.WriteLine "module " & G
  For Index = 1 To 3
    Counted L
  Next Index
  Console.WriteLine "static " & L
  G = 1
  Alias G
  Console.WriteLine "G " & G

  Console.WriteLine "integer"
  I = 1
  Show I
  Store I, 2.5
  Console.WriteLine "after " & I
  Store I, 40000
  Console.WriteLine "after " & I

  Console.WriteLine "string"
  S = "s"
  Show S
  Append S
  Console.WriteLine "after " & S
  Store S, 12
  Console.WriteLine "after " & S
  Store S, Null
  Console.WriteLine "after " & S
  Store S, True
  Console.WriteLine "after " & S
  S = "abc"
  MidOne S, "x"
  Console.WriteLine "after " & S

  Console.WriteLine "double"
  D = 1
  Show D
  AddOne D
  Console.WriteLine "after " & D
  Store D, "x"
  Console.WriteLine "after " & D

  Console.WriteLine "boolean"
  B = False
  Show B
  Store B, 5
  Console.WriteLine "after " & B
  Store B, "x"
  Console.WriteLine "after " & B
  B = True
  AddOne B
  Console.WriteLine "after " & B

  Console.WriteLine "byte"
  Y = 250
  Show Y
  Store Y, 300
  Console.WriteLine "after " & Y
  Store Y, -1
  Console.WriteLine "after " & Y
  AddOne Y
  Console.WriteLine "after " & Y

  Console.WriteLine "currency"
  C = 1
  Show C
  Store C, 2.00005
  Console.WriteLine "after " & C

  Console.WriteLine "date"
  T = DateSerial(2000, 1, 2)
  Console.WriteLine "  in " & VarType(T)
  AddOne T
  Console.WriteLine "after " & Day(T)
  StoreQuiet T, 5
  Console.WriteLine "after " & Year(T) & " " & Day(T)

  Console.WriteLine "element"
  A(2) = 10
  Show A(2)
  AddOne A(2)
  Console.WriteLine "after " & A(2)
  N(2) = "n"
  Append N(2)
  Console.WriteLine "after " & N(2)
  ReDim R(1 To 2)
  R(2) = 21
  Twice R(2)
  Console.WriteLine "after " & R(2)

  Console.WriteLine "field"
  P.Count = 3
  P.Label = "p"
  AddOne P.Count
  Append P.Label
  Console.WriteLine "after " & P.Count & " " & P.Label

  Console.WriteLine "object"
  Set K = New Kid
  K.Name = "k"
  Console.WriteLine "vartype " & VarType(K) & " " & TypeName(K)
  SetKid K
  Console.WriteLine "after " & K.Name
  LetFive K
  Console.WriteLine "after " & K.Name
  SetNothing K
  Console.WriteLine "after " & (K Is Nothing)
  Set O = New Other
  O.Count = 4
  AddOne O.Count
  Console.WriteLine "field of object " & O.Count
  L = 1
  O.Bump L
  Console.WriteLine "method " & L
  O.Value = L
  Console.WriteLine "property " & L

  Console.WriteLine "variant"
  V = 5
  AddOne V
  Console.WriteLine "after " & V
  Store V, "abc"
  Console.WriteLine "after " & V & " " & VarType(V)

  Console.WriteLine "no trap"
  L = 1
  StoreNoTrap L, "x"
  Console.WriteLine "after " & L & " " & Err.Number
End Sub
