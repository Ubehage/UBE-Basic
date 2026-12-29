'AddressOf (T42): each parameter and result type the system can pass, called the way the system calls. The
'callers below are Asm: two whole numbers go in rcx and rdx (Windows x64) and in rdi and rsi (System V) at
'once, floating-point ones in xmm0 and xmm1 (both), so one program tests both conventions. The bits above a
'narrow parameter are not the callee's (a Byte reads 8 bits); a narrow result is widened to 32 bits.
Option Explicit

Private Type Pair
  A As Long
  B As Long
End Type

Private Hits As Long

'Calls the routine at Address with two whole numbers and gives back rax.
Private Function CallWhole(ByVal Address As LongPtr, ByVal A As LongLong, ByVal B As LongLong) As LongLong
  Dim R As LongLong
  Asm Uses rdi, rsi
    mov rax, Address
    mov rcx, A
    mov rdi, rcx
    mov rdx, B
    mov rsi, rdx
    push rbx
    mov rbx, rsp
    and rsp, -16
    sub rsp, 32
    call rax
    mov rsp, rbx
    pop rbx
    mov R, rax
  End Asm
  CallWhole = R
End Function

'The same, giving back eax alone (a 32-bit result).
Private Function CallLong(ByVal Address As LongPtr, ByVal A As LongLong, ByVal B As LongLong) As Long
  Dim R As Long
  Asm Uses rdi, rsi
    mov rax, Address
    mov rcx, A
    mov rdi, rcx
    mov rdx, B
    mov rsi, rdx
    push rbx
    mov rbx, rsp
    and rsp, -16
    sub rsp, 32
    call rax
    mov rsp, rbx
    pop rbx
    mov R, eax
  End Asm
  CallLong = R
End Function

'Two Doubles in xmm0 and xmm1, a Double back in xmm0.
Private Function CallDouble(ByVal Address As LongPtr, ByVal A As Double, ByVal B As Double) As Double
  Dim R As Double
  Asm
    mov rax, Address
    movsd xmm0, A
    movsd xmm1, B
    push rbx
    mov rbx, rsp
    and rsp, -16
    sub rsp, 32
    call rax
    mov rsp, rbx
    pop rbx
    movsd R, xmm0
  End Asm
  CallDouble = R
End Function

'Two Singles in xmm0 and xmm1, a Single back in xmm0.
Private Function CallSingle(ByVal Address As LongPtr, ByVal A As Single, ByVal B As Single) As Single
  Dim R As Single
  Asm
    mov rax, Address
    movss xmm0, A
    movss xmm1, B
    push rbx
    mov rbx, rsp
    and rsp, -16
    sub rsp, 32
    call rax
    mov rsp, rbx
    pop rbx
    movss R, xmm0
  End Asm
  CallSingle = R
End Function

'A whole number then a Double: Windows passes them in rcx and xmm1, System V in rdi and xmm0.
Private Function CallMixed(ByVal Address As LongPtr, ByVal A As LongLong, ByVal B As Double) As Double
  Dim R As Double
  Asm Uses rdi, rsi
    mov rax, Address
    mov rcx, A
    mov rdi, rcx
    movsd xmm0, B
    movsd xmm1, B
    push rbx
    mov rbx, rsp
    and rsp, -16
    sub rsp, 32
    call rax
    mov rsp, rbx
    pop rbx
    movsd R, xmm0
  End Asm
  CallMixed = R
End Function

Private Function AddWhole(ByVal A As Long, ByVal B As Long) As Long
  AddWhole = A + B
End Function

Private Function Small(ByVal B As Byte, ByVal I As Integer) As Integer
  Small = I - B
End Function

Private Function Flag(ByVal B As Boolean) As Boolean
  Flag = Not B
End Function

Private Function Opposite(ByVal B As Byte) As Byte
  Opposite = 255 - B
End Function

Private Function Big(ByVal A As LongLong, ByVal P As LongPtr) As LongLong
  Big = A * 3 + P
End Function

Private Function Half(ByVal D As Double, ByVal E As Double) As Double
  Half = (D + E) / 2
End Function

Private Function Times(ByVal S As Single, ByVal T As Single) As Single
  Times = S * T
End Function

Private Function Mixed(ByVal N As Long, ByVal D As Double) As Double
  Mixed = N + D
End Function

Private Function Money(ByVal C As Currency) As Currency
  Money = C * 2
End Function

Private Function Tomorrow(ByVal D As Date) As Date
  Tomorrow = D + 1
End Function

Private Sub Bump(ByRef N As Long, ByRef D As Double)
  N = N + 1
  D = D * 2
End Sub

Private Function Sum(ByRef P As Pair) As Long
  Sum = P.A + P.B
  P.A = 0
End Function

Private Function Wide(ByRef W As Long128) As LongLong
  Wide = W \ 1000
End Function

Private Sub Hello()
  Hits = Hits + 1
End Sub

Sub Main()
  Dim N As Long
  Dim D As Double
  Dim R As Pair
  Dim W As Long128
  Console.Show
  Console.WriteLine "whole " & CallWhole(AddressOf AddWhole, 40, 2)
  Console.WriteLine "small " & CallLong(AddressOf Small, &H100000003, &HFFFF000A&)
  Console.WriteLine "flag " & CallLong(AddressOf Flag, 0, 0) & " " & CallLong(AddressOf Flag, -1, 0)
  Console.WriteLine "byte " & CallLong(AddressOf Opposite, 55, 0)
  Console.WriteLine "big " & CallWhole(AddressOf Big, (1099511627776 + 0), 5)
  Console.WriteLine "double " & CLng(CallDouble(AddressOf Half, 1.5, 2.25) * 1000)
  Console.WriteLine "single " & CLng(CallSingle(AddressOf Times, 1.5!, 3!) * 1000)
  Console.WriteLine "mixed " & CLng(CallMixed(AddressOf Mixed, 7, 0.25) * 1000)
  Console.WriteLine "currency " & CallWhole(AddressOf Money, 15000, 0)
  Console.WriteLine "date " & CLng(CallDouble(AddressOf Tomorrow, 2.5, 0) * 1000)
  N = 41
  D = 1.25
  Call CallWhole(AddressOf Bump, VarPtr(N), VarPtr(D))
  Console.WriteLine "byref " & N & " " & CLng(D * 1000)
  R.A = 30
  R.B = 12
  Console.WriteLine "record " & CallWhole(AddressOf Sum, VarPtr(R), 0) & " " & R.A
  W = 1234567890123456789
  W = W * 100
  Console.WriteLine "long128 " & CallWhole(AddressOf Wide, VarPtr(W), 0)
  Call CallWhole(AddressOf Hello, 0, 0)
  Call CallWhole(AddressOf Hello, 0, 0)
  Console.WriteLine "sub " & Hits & " err " & Err.Number
End Sub
