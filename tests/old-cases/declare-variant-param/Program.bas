Option Explicit

Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, V As Variant, W As Variant) As LongPtr
Private Declare Function CallB Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal V As Variant, ByVal W As Variant) As LongPtr

Private Seen As String

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Seen = "seen " & PeekInteger(WParam) & " " & PeekLongLong(WParam + 8) & " " & PeekInteger(LParam) & " " & Hex$(PeekLongLong(LParam + 8))
  PokeLongLong WParam + 8, 77
  PokeInteger LParam, 3
  PokeLongLong LParam + 8, 8
  Proc = 1
End Function

Sub Main()
  Dim V As Variant, W As Variant, A(1) As Variant
  Console.Show
  V = 5&
  W = 2.5
  Call CallR(AddressOf Proc, 0, 1, V, W)
  Console.WriteLine Seen
  Console.WriteLine "byref " & V & " " & VarType(V) & " " & W & " " & VarType(W)
  V = 6&: W = 3.5
  Call CallB(AddressOf Proc, 0, 1, V, W)
  Console.WriteLine "byval " & V & " " & W
  A(1) = 9&
  Call CallR(AddressOf Proc, 0, 1, A(1), (V + 1))
  Console.WriteLine "element " & A(1) & " " & V
End Sub
