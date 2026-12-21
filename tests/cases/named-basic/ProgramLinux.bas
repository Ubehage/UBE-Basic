' Linux's version (Linux has no kernel32's GetModuleHandleW): the Declare called with named arguments is libc's
' dlopen, whose 0 name gives the program itself (as GetModuleHandleW(0) does), its arguments named in the other order.
Option Explicit
Private Declare Function OpenLibrary Lib "libc.so.6" Alias "dlopen" (ByVal FileName As LongPtr, ByVal Flags As Long) As LongPtr
Dim Order As String
Function F(A As Long, Optional B As Long = 10, Optional ByVal C As String = "c") As String
  F = A & "," & B & "," & C
End Function
Sub S(ByVal X As Long, Optional ByVal Y As Long = 7)
  Console.WriteLine "S " & X & " " & Y
End Sub
Sub Twice(ByRef V As Long, ByVal W As Long)
  V = V * 2 + W
End Sub
Function Mark(ByVal N As Long) As Long
  Order = Order & N
  Mark = N
End Function
Function Three(ByVal P As Long, ByVal Q As Long, ByVal R As Long) As String
  Three = P & Q & R
End Function
Sub Main()
  Console.Show
  Dim L As Long
  Dim T As String
  Console.WriteLine F(A:=1)
  Console.WriteLine F(1, C:="x")
  Console.WriteLine F(C:="y", A:=2)
  Console.WriteLine F(b:=3, a:=4)
  Console.WriteLine F(1, , C:="z")
  Console.WriteLine F(A :=5) & " " & F(A: =6)
  S X:=5
  S Y:=1, X:=2
  Call S(Y:=3, X:=4)
  L = 3
  Twice W:=1, V:=L
  Console.WriteLine "L " & L
  Order = ""
  T = Three(R:=Mark(3), P:=Mark(1), Q:=Mark(2))
  Console.WriteLine T & " order " & Order
  Order = ""
  T = Three(Mark(1), R:=Mark(3), Q:=Mark(2))
  Console.WriteLine T & " order " & Order
  Console.WriteLine "Declare " & (OpenLibrary(Flags:=2, FileName:=0) <> 0)
End Sub
