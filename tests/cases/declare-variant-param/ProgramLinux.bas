'Linux's version (Linux has no user32's CallWindowProcW): libc's bsearch stands in. bsearch(Key, Base, 1, 24,
'Compare) calls the program's Compare with the address of Key first and the address of its one element (Base)
'second, as CallWindowProcW passed V and W on to the window procedure: the same checks, the same output. ByRef, the
'DLL gets the address of the Variant's 24 bytes as UBE holds them and what it writes there stays; ByVal, the address
'of a copy, so the program's Variant keeps its value; an element goes as itself, an expression as a copy.
Option Explicit

Private Declare Function FindR Lib "libc.so.6" Alias "bsearch" (V As Variant, W As Variant, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function FindB Lib "libc.so.6" Alias "bsearch" (ByVal V As Variant, ByVal W As Variant, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

Private Seen As String

Function Proc(ByVal WParam As LongPtr, ByVal LParam As LongPtr) As Long
  Seen = "seen " & PeekInteger(WParam) & " " & PeekLongLong(WParam + 8) & " " & PeekInteger(LParam) & " " & Hex$(PeekLongLong(LParam + 8))
  PokeLongLong WParam + 8, 77
  PokeInteger LParam, 3
  PokeLongLong LParam + 8, 8
  Proc = 0
End Function

Sub Main()
  Dim V As Variant, W As Variant, A(1) As Variant
  Console.Show
  V = 5&
  W = 2.5
  Call FindR(V, W, 1, 24, AddressOf Proc)
  Console.WriteLine Seen
  Console.WriteLine "byref " & V & " " & VarType(V) & " " & W & " " & VarType(W)
  V = 6&: W = 3.5
  Call FindB(V, W, 1, 24, AddressOf Proc)
  Console.WriteLine "byval " & V & " " & W
  A(1) = 9&
  Call FindR(A(1), (V + 1), 1, 24, AddressOf Proc)
  Console.WriteLine "element " & A(1) & " " & V
End Sub
