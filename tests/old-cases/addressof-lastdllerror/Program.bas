'Err.LastDllError inside a callback, and the last error a callback leaves to the code that called it. Outside code
'(machine code of the program's own, as the caller of a callback in a DLL would be) sets the thread's last error, calls
'back into the program, and reads the last error as soon as the callback returns; twice. The callback first reads the
'last error the outside code set (4711, then 4712; a Declare of GetLastError, before anything else), calls a Declare
'that fails (GetModuleHandleW of a module that is nowhere: 126), reads Err.LastDllError, sets the last error with
'SetLastError (555, then 556) and reads Err.LastDllError again. Once on the main thread (called through Asm) and once on
'a thread of its own (its first callback there makes the thread's context).
Option Explicit

Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal Name As String) As LongPtr
Private Declare Function GetProcAddress Lib "kernel32" (ByVal Module As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal Address As LongPtr, ByVal Size As LongPtr, ByVal Kind As Long, ByVal Protect As Long) As LongPtr
Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long
Private Declare Sub SetLastError Lib "kernel32" (ByVal Code As Long)
Private Declare Function GetLastError Lib "kernel32" () As Long

'The outside caller, made by LLVM's clang (clang -c --target=x86_64-pc-windows-msvc) from this assembly; each
'0x1111... is a place Main fills in:
'    push rbx
'    push rsi
'    sub rsp, 40
'    movabs rbx, 0x1111111111111111   ; SetLastError
'    movabs rsi, 0x3333333333333333   ; where the results go
'    mov ecx, 4711
'    call rbx
'    mov ecx, 555
'    movabs rax, 0x2222222222222222   ; the program's callback
'    call rax
'    movabs rax, 0x4444444444444444   ; GetLastError
'    call rax
'    mov dword ptr [rsi], eax
'    (the same with 4712 and 556, the result at [rsi + 4])
'    xor eax, eax
'    add rsp, 40
'    pop rsi
'    pop rbx
'    ret
Private Const MACHINE_CODE As String = "53564883EC2848BB111111111111111148BE3333333333333333B967120000FFD3B92B02000048B82222222222222222" & _
  "FFD048B84444444444444444FFD08906B968120000FFD3B92C02000048B82222222222222222FFD048B84444444444444444FFD089460431C0" & _
  "4883C4285E5BC3"
Private Const RESULT As Long = &H800

Private Code As LongPtr
Private Calls As Long
Private Entered(3) As Long
Private Failed(3) As Long
Private After(3) As Long

'Returns the address of a kernel32 function (0 when there is none).
Private Function Kernel32Function(ByVal Name As String) As LongPtr
  Dim Bytes() As Byte
  Dim Index As Long
  ReDim Bytes(Len(Name))
  For Index = 1 To Len(Name)
    Bytes(Index - 1) = AscW(Mid$(Name, Index, 1))
  Next Index
  Kernel32Function = GetProcAddress(GetModuleHandleW("kernel32.dll"), VarPtr(Bytes(0)))
End Function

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

'The procedure the outside code calls back: the last error it was called with (read first, so that nothing of the
'program's comes before it), a Declare that fails, then SetLastError with the value it is given.
Private Function Callback(ByVal Value As LongPtr) As LongPtr
  Dim First As Long
  Dim Module As LongPtr
  First = GetLastError()
  Entered(Calls) = First
  Module = GetModuleHandleW("no-such-module.dll")
  Failed(Calls) = Err.LastDllError
  SetLastError CLng(Value)
  After(Calls) = Err.LastDllError
  Calls = (Calls + 1)
  Callback = 0
End Function

'Writes what the callbacks of one run saw and what the outside code read after each.
Private Sub Report(ByVal Title As String, ByVal First As Long)
  Console.WriteLine Title & ": inside, at the start " & CStr(Entered(First)) & ", after the failing call " & CStr(Failed(First)) & _
    " and after SetLastError " & CStr(After(First)) & ", then " & CStr(Entered(First + 1)) & ", " & CStr(Failed(First + 1)) & " and " & CStr(After(First + 1)) & "; the caller read " & CStr(PeekLong(Code + RESULT)) & _
    " and " & CStr(PeekLong(Code + RESULT + 4))
End Sub

Function Main() As Long
  Dim Index As Long
  Dim Thread As LongPtr
  Console.Show
  'MEM_COMMIT | MEM_RESERVE, PAGE_EXECUTE_READWRITE.
  Code = VirtualAlloc(0, 4096, &H3000, &H40)
  If (Code = 0) Then
    Console.WriteLine "no memory for the machine code"
    Main = 1
    Exit Function
  End If
  For Index = 0 To ((Len(MACHINE_CODE) \ 2) - 1)
    PokeByte (Code + Index), CByte("&H" & Mid$(MACHINE_CODE, (2 * Index) + 1, 2))
  Next Index
  PokeLongPtr (Code + &H8), Kernel32Function("SetLastError")
  PokeLongPtr (Code + &H12), (Code + RESULT)
  PokeLongPtr (Code + &H28), AddressOf Callback
  PokeLongPtr (Code + &H4E), AddressOf Callback
  PokeLongPtr (Code + &H34), Kernel32Function("GetLastError")
  PokeLongPtr (Code + &H5A), Kernel32Function("GetLastError")
  CallCode Code
  Report "main thread", 0
  PokeLong (Code + RESULT), 0
  PokeLong (Code + RESULT + 4), 0
  Thread = CreateThread(0, 0, Code, 0, 0, 0)
  If (Thread = 0) Then
    Console.WriteLine "no thread"
    Main = 1
    Exit Function
  End If
  Call WaitForSingleObject(Thread, 60000)
  Call CloseHandle(Thread)
  Report "a thread of its own", 2
End Function
