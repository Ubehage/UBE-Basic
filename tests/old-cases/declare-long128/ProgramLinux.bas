' Linux's version (Linux has no kernel32's RtlMoveMemory): Linux's own rule for a Long128 (LANGUAGE.md "Linux").
' ByRef goes as its address: libc's memmove copies it (as RtlMoveMemory does on Windows). ByVal goes in two
' whole-number registers, low half first, and a Long128 result comes back in two (rax, rdx), as C's __int128:
' libgcc_s.so.1's own __int128 routines show it (__negti2 negates, __divti3 and __modti3 divide, __multi3
' multiplies), with values whose two halves both count. A ByVal Long128 that no longer fits in the registers left
' goes on the stack whole, and a whole number after it still takes the register left: libc's snprintf, declared
' with fixed parameters, reads the registers (%ld) and then the stack (%lx). The caller's own value stays as it was.
Private Declare Sub CopyByRef Lib "libc.so.6" Alias "memmove" (ByRef Target As Long128, ByRef Source As Long128, ByVal Length As LongPtr)
Private Declare Function Negated Lib "libgcc_s.so.1" Alias "__negti2" (ByVal Value As Long128) As Long128
Private Declare Function Divided Lib "libgcc_s.so.1" Alias "__divti3" (ByVal Value As Long128, ByVal By As Long128) As Long128
Private Declare Function Remainder Lib "libgcc_s.so.1" Alias "__modti3" (ByVal Value As Long128, ByVal By As Long128) As Long128
Private Declare Function Multiplied Lib "libgcc_s.so.1" Alias "__multi3" (ByVal Value As Long128, ByVal By As Long128) As Long128
Private Declare Function Printed Lib "libc.so.6" Alias "snprintf" (ByRef Buffer As Byte, ByVal Room As LongPtr, ByRef Form As Byte, _
  ByVal I1 As LongPtr, ByVal I2 As LongPtr, ByVal Value As Long128, ByVal I3 As LongPtr) As Long
Private Declare Function PrintedFirst Lib "libc.so.6" Alias "snprintf" (ByRef Buffer As Byte, ByVal Room As LongPtr, ByRef Form As Byte, _
  ByVal Value As Long128, ByVal I1 As LongPtr) As Long

Private Buffer(199) As Byte
Private Form() As Byte

'Makes Form the text S, ended by a 0.
Private Sub SetForm(ByVal S As String)
  Dim Index As Long
  ReDim Form(Len(S))
  For Index = 1 To Len(S)
    Form(Index - 1) = Asc(Mid$(S, Index, 1))
  Next Index
  Form(Len(S)) = 0
End Sub

'Shows Title and what snprintf wrote (Written bytes of Buffer).
Private Sub Show(ByVal Title As String, ByVal Written As Long)
  Dim Index As Long
  Dim S As String
  For Index = 0 To (Written - 1)
    S = S & Chr$(Buffer(Index))
  Next Index
  Console.WriteLine Title & " " & S
End Sub

Sub Main()
  Dim A As Long128
  Dim B As Long128
  Dim Big As Long128
  Dim Two64 As Long128

  Console.Show
  A = -170141183460469231731687303715884105727
  CopyByRef B, A, 16
  Console.WriteLine "byref " & CStr(B = A)
  Console.WriteLine "negated " & CStr(Negated(A)) & " " & CStr(Negated(A + 1))
  Two64 = 18446744073709551616
  Big = ((Two64 * 68719476736) + 5)
  Console.WriteLine "divided " & CStr(Divided(Big, Two64)) & " " & CStr(Remainder(Big, Two64)) & " " & CStr(Divided(-Big, 7))
  Console.WriteLine "multiplied " & CStr(Multiplied(-(Two64 \ 2), 2)) & " " & CStr(Multiplied(Two64 + 3, Two64 - 1))
  SetForm "%lx %lx %ld"
  Show "registers", PrintedFirst(Buffer(0), 200, Form(0), (Two64 * 4096) + 255, 3)
  SetForm "%ld %ld %ld %lx %lx"
  Show "stack", Printed(Buffer(0), 200, Form(0), 1, 2, (Two64 * 4096) + 255, 3)
  Console.WriteLine "kept " & CStr(A = -170141183460469231731687303715884105727)
End Sub
