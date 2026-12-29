Option Explicit

'With the memory full or nearly full, the Variant functions fail with error 7 or give their right result, and
'what they were stored into keeps its value (T38). Each check reads what the statement left once the memory is
'given back, so the checks cannot fail for want of memory themselves (since 0.0.300 an error in a condition goes on
'as On Error Resume Next says, no longer as False). Main gives 100000, plus a bit for each check that does not
'hold: 1 TypeName, 2 CVar, 4 Array, 8 IsNumeric, 16 Mid on a Variant holding a number (it must keep the
'number).

Private Parts(0 To 99999) As String
Private Count As Long

'Fills the memory with Strings, halving their size until not even one character fits.
Private Sub FillMemory()
  'Each String that does not fit fails its statement (error 7), which this loop reads to go on smaller.
  On Error Resume Next
  Dim Size As Long

  Size = 1048576
  Do While ((Size > 0) And (Count < 99999))
    Parts(Count) = String$(Size, "a")
    If (Err.Number = 0) Then
      Count = (Count + 1)
    Else
      Err.Clear
      Size = (Size \ 2)
    End If
  Loop
End Sub

'Gives the memory back.
Private Sub FreeMemory()
  On Error Resume Next
  Dim Index As Long

  For Index = 0 To (Count - 1)
    Parts(Index) = ""
  Next Index
  Count = 0
End Sub

'Gives back the last Pieces Strings FillMemory made (the smallest), so a little memory is free.
Private Sub FreeLast(ByVal Pieces As Long)
  On Error Resume Next
  Do While ((Pieces > 0) And (Count > 0))
    Count = (Count - 1)
    Parts(Count) = ""
    Pieces = (Pieces - 1)
  Loop
End Sub

Function Main() As Long
  On Error Resume Next
  Dim Bad As Long
  Dim Room As Long
  Dim S As String
  Dim T As String
  Dim V As Variant
  Dim R As Variant
  Dim B As Boolean
  Dim E As Long

  T = "some words"
  V = 12345
  For Room = 1 To 24
    'TypeName.
    FreeMemory
    S = "kept"
    FillMemory
    FreeLast Room
    Err.Clear
    S = TypeName(V)
    E = Err.Number
    FreeMemory
    If (E = 0) Then
      If (S <> "Integer") Then Bad = (Bad Or 1)
    ElseIf ((E <> 7) Or (S <> "kept")) Then
      Bad = (Bad Or 1)
    End If
    'CVar.
    FreeMemory
    R = "kept"
    FillMemory
    FreeLast Room
    Err.Clear
    R = CVar(T)
    E = Err.Number
    FreeMemory
    If (E = 0) Then
      If (R <> T) Then Bad = (Bad Or 2)
    ElseIf ((E <> 7) Or (VarType(R) <> 8)) Then
      Bad = (Bad Or 2)
    ElseIf (R <> "kept") Then
      Bad = (Bad Or 2)
    End If
    'Array.
    FreeMemory
    R = "kept"
    FillMemory
    FreeLast Room
    Err.Clear
    R = Array(T, T)
    E = Err.Number
    FreeMemory
    If (E = 0) Then
      If Not IsArray(R) Then
        Bad = (Bad Or 4)
      ElseIf ((R(0) <> T) Or (R(1) <> T)) Then
        Bad = (Bad Or 4)
      End If
    ElseIf ((E <> 7) Or IsArray(R)) Then
      Bad = (Bad Or 4)
    ElseIf (R <> "kept") Then
      Bad = (Bad Or 4)
    End If
    'Mid makes a Variant holding a number text first; failing, it keeps the number.
    FreeMemory
    V = 12345
    FillMemory
    FreeLast Room
    Err.Clear
    Mid$(V, 1, 1) = "9"
    E = Err.Number
    FreeMemory
    If (E = 0) Then
      If (V <> "92345") Then Bad = (Bad Or 16)
    ElseIf ((E <> 7) Or (VarType(V) <> 2)) Then
      Bad = (Bad Or 16)
    ElseIf (V <> 12345) Then
      Bad = (Bad Or 16)
    End If
  Next Room
  FreeMemory
  'IsNumeric of a String needs a copy of it.
  R = "12"
  B = True
  FillMemory
  Err.Clear
  B = IsNumeric(R)
  E = Err.Number
  FreeMemory
  If ((E = 0) And Not B) Then Bad = (Bad Or 8)
  If ((E <> 0) And ((E <> 7) Or Not B)) Then Bad = (Bad Or 8)
  FreeMemory
  'Mid makes the Variant text first.
  V = 12345
  FillMemory
  Err.Clear
  Mid$(V, 1, 1) = "9"
  E = Err.Number
  FreeMemory
  If (E = 0) Then
    If (V <> "92345") Then Bad = (Bad Or 16)
  ElseIf ((E <> 7) Or (VarType(V) <> 2)) Then
    Bad = (Bad Or 16)
  ElseIf (V <> 12345) Then
    Bad = (Bad Or 16)
  End If
  FreeMemory
  Main = (100000 + Bad)
End Function
