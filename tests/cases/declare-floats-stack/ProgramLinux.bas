' Linux's version (Linux has no GDI+, and no library function takes more than 8 Singles): Linux's own rule is
' tested instead. On x86-64 Linux the first 8 floating-point arguments go in registers xmm0 to xmm7 and the 6 first
' whole numbers in their own registers, counted apart; what does not fit goes on the stack in order. libc's
' snprintf shows all ten Singles: it is declared with the ten Singles and four whole numbers as fixed parameters and
' an empty ParamArray, so the call is a variadic one (al holds the number of vector registers) and snprintf keeps
' xmm0 to xmm7 for its format, as it does for any variadic call. The format reads the whole-number registers (%ld),
' then the stack (%08x reads a Single's 4 bytes from its 8-byte stack place), then the 8 float registers in order
' (%.13a reads each as a Double: its last 8 hex digits are the register's low 32 bits, the Single's bits, whatever
' the register's upper bits hold). 10 Singles mixed with 4 whole numbers: 3 whole numbers still fit in registers
' between Singles 1 to 3 (were they counted together, they would not), Singles 1 to 8 are in xmm0 to xmm7 in their
' order (1.5 = &H3FC00000 ... 8.5 = &H41080000), and Singles 9 and 10 (9.5 = &H41180000, 10.5 = &H41280000) and
' the 4th whole number are on the stack in that order.
Declare Function Printed Lib "libc.so.6" Alias "snprintf" (ByRef Buffer As Byte, ByVal Room As LongPtr, ByRef Form As Byte, _
  ByVal S1 As Single, ByVal I1 As LongPtr, ByVal S2 As Single, ByVal I2 As LongPtr, ByVal S3 As Single, ByVal I3 As LongPtr, _
  ByVal S4 As Single, ByVal S5 As Single, ByVal S6 As Single, ByVal S7 As Single, ByVal S8 As Single, _
  ByVal S9 As Single, ByVal S10 As Single, ByVal I4 As LongPtr, ParamArray Rest()) As Long

Private Buffer(399) As Byte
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

Sub Main()
  Dim Written As Long
  Dim Index As Long
  Dim S As String
  Dim Parts() As String
  Dim T As String
  Dim Nine As Single
  Dim Four As Single
  Console.Show
  SetForm "%ld %ld %ld %08x %08x %ld %.13a %.13a %.13a %.13a %.13a %.13a %.13a %.13a"
  Nine = 9.5
  Four = 4.5
  Written = Printed(Buffer(0), 400, Form(0), 1.5, 1, 2.5, 2, 3.5, 3, Four, 5.5, 6.5, 7.5, 8.5, Nine, 10.5, 4)
  For Index = 0 To (Written - 1)
    S = S & Chr$(Buffer(Index))
  Next Index
  Parts = Split(S, " ")
  T = "stack"
  For Index = 0 To 5
    T = T & " " & Parts(Index)
  Next Index
  Console.WriteLine T
  T = "registers"
  For Index = 6 To 13
    T = T & " " & Mid$(Parts(Index), (InStr(Parts(Index), "p") - 8), 8)
  Next Index
  Console.WriteLine T
End Sub
