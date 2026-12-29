Private Type NameTable
  Size As Long
  Count As Long
  Keys() As String
  Nodes() As Long
End Type

Private Sub Grow(Names As NameTable)
  Dim OldKeys() As String
  Dim OldNodes() As Long
  Dim Index As Long

  OldKeys = Names.Keys
  OldNodes = Names.Nodes
  Names.Size = (Names.Size * 2&)
  ReDim Names.Keys(0 To (Names.Size - 1)) As String
  ReDim Names.Nodes(0 To (Names.Size - 1)) As Long
  For Index = 0 To UBound(OldKeys)
    Names.Keys(Index * 2) = OldKeys(Index) & "!"
    Names.Nodes(Index * 2) = OldNodes(Index)
  Next Index
End Sub

Function Main() As Long
  Dim S() As String
  Dim T() As String
  Dim Names As NameTable
  ReDim S(0 To 1)
  S(1) = "x"
  T = S
  S(1) = "y"
  If (UBound(T) <> 1) Or (T(1) <> "x") Or (T(0) <> "") Then Exit Function
  Names.Size = 2
  ReDim Names.Keys(0 To 1)
  ReDim Names.Nodes(0 To 1)
  Names.Keys(1) = "k": Names.Nodes(1) = 7
  Grow Names
  If (UBound(Names.Keys) <> 3) Or (Names.Keys(2) <> "k!") Or (Names.Nodes(2) <> 7) Or (Names.Keys(0) <> "!") Then Exit Function
  If (Err.Number = 0) Then Main = 1
End Function
