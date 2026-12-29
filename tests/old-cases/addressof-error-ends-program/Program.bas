'An error that leaves a procedure the system calls (AddressOf) ends the program: nobody can take it (VB6: fatal).
Option Explicit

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

Private Function Raises(ByVal A As LongLong, ByVal B As LongLong) As LongLong
  Raises = 9
  Err.Raise 1234
  Raises = 10
End Function

Function Main() As Long
  On Error Resume Next
  Main = CLng(CallWhole(AddressOf Raises, 1, 2))
  Main = Main + 5
End Function
