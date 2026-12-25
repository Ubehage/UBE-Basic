'Linux's form: Err.LastDllError is errno there. Outside code (machine code of the program's own, as a library's caller
'would be) sets errno, calls back into the program, and reads errno as soon as the callback returns; twice. The callback
'first reads the errno the outside code set (4711, then 4712; through __errno_location, before anything else), then
'calls a Declare that fails (close(-1): EBADF, 9), reads Err.LastDllError, sets errno (555, then 556) with a Declare of
'memcpy into errno's own place (__errno_location) and reads Err.LastDllError again. Once on the main thread (called
'through Asm) and once on a thread of its own (its first callback there makes the thread's context).
Option Explicit

Private Declare Function mmap Lib "libc.so.6" (ByVal Address As LongPtr, ByVal Size As LongPtr, ByVal Protect As Long, ByVal Flags As Long, ByVal File As Long, ByVal Offset As LongPtr) As LongPtr
Private Declare Function dlsym Lib "libc.so.6" (ByVal Library As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByVal Result As LongPtr) As Long
Private Declare Function CloseFile Lib "libc.so.6" Alias "close" (ByVal Descriptor As Long) As Long
Private Declare Function ErrnoPlace Lib "libc.so.6" Alias "__errno_location" () As LongPtr
Private Declare Sub CopyLong Lib "libc.so.6" Alias "memcpy" (ByVal Target As LongPtr, ByRef Source As Long, ByVal Bytes As LongPtr)

'The outside caller, made by LLVM's clang (clang -c --target=x86_64-linux-gnu) from this assembly (System V's calls);
'each 0x1111... is a place Main fills in:
'    push rbx
'    push r12
'    push r13
'    movabs rbx, 0x1111111111111111   ; __errno_location
'    movabs r12, 0x3333333333333333   ; where the results go
'    movabs r13, 0x2222222222222222   ; the program's callback
'    call rbx
'    mov dword ptr [rax], 4711
'    mov edi, 555
'    call r13
'    call rbx
'    mov eax, dword ptr [rax]
'    mov dword ptr [r12], eax
'    (the same with 4712 and 556, the result at [r12 + 4])
'    xor eax, eax
'    pop r13
'    pop r12
'    pop rbx
'    ret
Private Const MACHINE_CODE As String = "534154415548BB111111111111111149BC333333333333333349BD2222222222222222FFD3C70067120000BF2B020000" & _
  "41FFD5FFD38B0041890424FFD3C70068120000BF2C02000041FFD5FFD38B00418944240431C0415D415C5BC3"
Private Const RESULT As Long = &H800

Private Code As LongPtr
Private Calls As Long
Private Entered(3) As Long
Private Failed(3) As Long
Private After(3) As Long

'Calls the procedure at Address with no arguments that it reads, through Asm.
Private Sub CallCode(ByVal Address As LongPtr)
  Asm Uses rdi, rsi
    mov rax, Address
    xor ecx, ecx
    xor edi, edi
    push rbx
    mov rbx, rsp
    and rsp, -16
    sub rsp, 32
    call rax
    mov rsp, rbx
    pop rbx
  End Asm
End Sub

'Sets errno, as SetLastError sets Windows' last error.
Private Sub SetErrno(ByVal Code As Long)
  CopyLong ErrnoPlace(), Code, 4
End Sub

'The procedure the outside code calls back: the errno it was called with (read first, so that nothing of the program's
'comes before it), a Declare that fails, then errno set to the value it is given.
Private Function Callback(ByVal Value As LongPtr) As LongPtr
  Dim First As Long
  Dim Result As Long
  First = PeekLong(ErrnoPlace())
  Entered(Calls) = First
  Result = CloseFile(-1)
  Failed(Calls) = Err.LastDllError
  SetErrno CLng(Value)
  After(Calls) = Err.LastDllError
  Calls = (Calls + 1)
  Callback = 0
End Function

'Writes what the callbacks of one run saw and what the outside code read after each.
Private Sub Report(ByVal Title As String, ByVal First As Long)
  Console.WriteLine Title & ": inside, at the start " & CStr(Entered(First)) & ", after the failing call " & CStr(Failed(First)) & _
    " and after setting errno " & CStr(After(First)) & ", then " & CStr(Entered(First + 1)) & ", " & CStr(Failed(First + 1)) & " and " & CStr(After(First + 1)) & "; the caller read " & CStr(PeekLong(Code + RESULT)) & _
    " and " & CStr(PeekLong(Code + RESULT + 4))
End Sub

Function Main() As Long
  Dim Index As Long
  Dim Bytes() As Byte
  Dim Text As String
  Dim Thread As LongPtr
  Console.Show
  'PROT_READ | PROT_WRITE | PROT_EXEC, MAP_PRIVATE | MAP_ANONYMOUS.
  Code = mmap(0, 4096, 7, &H22, -1, 0)
  If ((Code = 0) Or (Code = -1)) Then
    Console.WriteLine "no memory for the machine code"
    Main = 1
    Exit Function
  End If
  For Index = 0 To ((Len(MACHINE_CODE) \ 2) - 1)
    PokeByte (Code + Index), CByte("&H" & Mid$(MACHINE_CODE, (2 * Index) + 1, 2))
  Next Index
  Text = "__errno_location"
  ReDim Bytes(Len(Text))
  For Index = 1 To Len(Text)
    Bytes(Index - 1) = AscW(Mid$(Text, Index, 1))
  Next Index
  'RTLD_DEFAULT (0): the process's own libraries.
  PokeLongPtr (Code + &H7), dlsym(0, VarPtr(Bytes(0)))
  PokeLongPtr (Code + &H11), (Code + RESULT)
  PokeLongPtr (Code + &H1B), AddressOf Callback
  CallCode Code
  Report "main thread", 0
  PokeLong (Code + RESULT), 0
  PokeLong (Code + RESULT + 4), 0
  If (pthread_create(Thread, 0, Code, 0) <> 0) Then
    Console.WriteLine "no thread"
    Main = 1
    Exit Function
  End If
  Call pthread_join(Thread, 0)
  Report "a thread of its own", 2
End Function
