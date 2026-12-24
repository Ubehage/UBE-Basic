'AddressOf (T42): errors inside a procedure the system calls never crash the program. Under Resume Next a run-time
'error skips its statement as anywhere (Err and LastError keep it), and so does Err.Raise; the caller of the system
'goes on (an error that left the procedure would end the program, 0.0.300). Callbacks nest; endless nesting ends with
'error 28 (out of stack space), as endless calls do. Called through Asm as in addressof-types.
Option Explicit

Private Levels As Long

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

Private Function Divides(ByVal A As Long, ByVal B As Long) As Long
  On Error Resume Next
  Divides = 5
  Divides = A \ B
  Divides = Divides + 1
End Function

Private Function Raises(ByVal A As Long, ByVal B As Long) As Long
  On Error Resume Next
  Raises = 9
  Err.Raise 1234
  Raises = 10
End Function

Private Function Handles(ByVal A As Long, ByVal B As Long) As Long
  On Error GoTo Failed
  Err.Raise 77
  Handles = 1
  Exit Function
Failed:
  Handles = Err.Number + 1
End Function

Private Function Nested(ByVal N As Long, ByVal Address As LongPtr) As Long
  If N = 0 Then Nested = 100 Else Nested = 1 + CallWhole(Address, N - 1, Address)
End Function

Private Function Endless(ByVal N As Long, ByVal Address As LongPtr) As Long
  On Error Resume Next
  Levels = N
  Endless = 1 + CallWhole(Address, N + 1, Address)
End Function

Sub Main()
  Dim Result As LongLong
  Console.Show
  Console.WriteLine "divides " & CallWhole(AddressOf Divides, 7, 0) & " " & Err.Number & " " & LastError.Number
  Err.Clear
  Console.WriteLine "raises " & CallWhole(AddressOf Raises, 0, 0) & " " & Err.Number & " " & LastError.Number
  Err.Clear
  Console.WriteLine "handles " & CallWhole(AddressOf Handles, 0, 0) & " " & Err.Number & " " & LastError.Number
  Console.WriteLine "nested " & CallWhole(AddressOf Nested, 10, AddressOf Nested) & " " & Err.Number
  Console.WriteLine "after " & CallWhole(AddressOf Nested, 3, AddressOf Nested)
  'Endless nesting: a callback that finds no stack for itself cannot run, and nothing can take that error 28: the
  'program ends with its message (0.0.300; until then the callback gave 0).
  Result = CallWhole(AddressOf Endless, 1, AddressOf Endless)
  Console.WriteLine "endless " & (Result > 10000) & " " & (Levels > 10000) & " " & (Result <= Levels) & " " & Err.Number & " " & LastError.Number
End Sub
