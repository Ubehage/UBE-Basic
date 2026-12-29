'Linux's form: there the start-up code has one way to a thread's stack limits (pthread_getattr_np), so there is no other
'way to make it take; the case checks what is common to both systems: outside code (machine code of the program's own,
'as a library's caller would be) sets errno to 4711, calls back into the program on a new thread (its first callback
'there, which makes its context), reads errno, sets 4712, calls back again and reads it again: both must stay as set.
Option Explicit

Private Declare Function mmap Lib "libc.so.6" (ByVal Address As LongPtr, ByVal Size As LongPtr, ByVal Protect As Long, ByVal Flags As Long, ByVal File As Long, ByVal Offset As LongPtr) As LongPtr
Private Declare Function dlsym Lib "libc.so.6" (ByVal Library As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByVal Result As LongPtr) As Long

'The outside caller, made by LLVM's clang from this assembly (System V's calls); each 0x1111... is a place Main fills in:
'    push rbx
'    movabs rbx, 0x1111111111111111   ; __errno_location
'    call rbx
'    mov dword ptr [rax], 4711
'    xor edi, edi
'    movabs rax, 0x2222222222222222   ; the program's callback
'    call rax
'    call rbx
'    mov eax, dword ptr [rax]
'    movabs rcx, 0x3333333333333333   ; where the results go
'    mov dword ptr [rcx], eax
'    (the same with 4712, the result at [rcx + 4])
'    xor eax, eax
'    pop rbx
'    ret
Private Const MACHINE_CODE As String = "5348BB1111111111111111FFD3C7006712000031FF48B82222222222222222FFD0FFD38B0048B93333333333333333" & _
  "8901FFD3C7006812000031FF48B82222222222222222FFD0FFD38B0048B9333333333333333389410431C05BC3"
Private Const RESULT As Long = &H800

'The procedure the outside code calls back: does nothing.
Private Function Quiet(ByVal Param As LongPtr) As LongPtr
  Quiet = 0
End Function

Function Main() As Long
  Dim Code As LongPtr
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
  PokeLongPtr (Code + &H3), dlsym(0, VarPtr(Bytes(0)))
  PokeLongPtr (Code + &H17), AddressOf Quiet
  PokeLongPtr (Code + &H3D), AddressOf Quiet
  PokeLongPtr (Code + &H27), (Code + RESULT)
  PokeLongPtr (Code + &H4D), (Code + RESULT)
  If (pthread_create(Thread, 0, Code, 0) <> 0) Then
    Console.WriteLine "no thread"
    Main = 1
    Exit Function
  End If
  Call pthread_join(Thread, 0)
  Console.WriteLine "errno after the first callback " & CStr(PeekLong(Code + RESULT)) & ", after the second " & CStr(PeekLong(Code + RESULT + 4))
End Function
