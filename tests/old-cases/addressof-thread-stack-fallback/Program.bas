'The start-up code's way for Windows Vista and 7, which have no GetCurrentThreadStackLimits, run on any Windows: the
'program puts a stand-in for GetProcAddress in its own import table (as programs that watch their calls do), which
'refuses GetCurrentThreadStackLimits as Windows 7 does (null, last error 127, ERROR_PROC_NOT_FOUND) and passes every
'other name on. A callback on a thread of its own then makes its context with the thread's environment block
'(@ube.thread.stacklimits' other way), and the stack limit it gets is checked against the thread's real limits
'(GetCurrentThreadStackLimits, or, where Windows has none, the two fields read by the program's own Asm). The same
'without the stand-in, through the function. Then outside code (machine code of the program's own, as a DLL's caller
'would be) sets the thread's last error to 4711, calls back into the program on a new thread (its first callback
'there, which makes its context) and reads the last error: it must still be 4711, with the lookup refused or not.
Option Explicit

Private Declare Function GetModuleHandleNone Lib "kernel32" Alias "GetModuleHandleW" (ByVal Name As LongPtr) As LongPtr
Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal Name As String) As LongPtr
Private Declare Function GetProcAddress Lib "kernel32" (ByVal Module As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal Address As LongPtr, ByVal Size As LongPtr, ByVal Kind As Long, ByVal Protect As Long) As LongPtr
Private Declare Function VirtualProtect Lib "kernel32" (ByVal Address As LongPtr, ByVal Size As LongPtr, ByVal Protect As Long, ByRef Old As Long) As Long
Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long
Private Declare Sub GetCurrentThreadStackLimits Lib "kernel32" (ByRef Low As LongPtr, ByRef High As LongPtr)

'The machine code: the stand-in for GetProcAddress (at 0) and the outside caller (at OUTER), made by LLVM's clang
'(clang -c --target=x86_64-pc-windows-msvc) from this assembly; each 0x1111... is a place MakeCode fills in:
'  hook:
'    cmp rdx, 0x10000
'    jb pass
'    movabs rax, 0x1111111111111111
'    cmp qword ptr [rdx], rax
'    jne pass
'    movabs rax, 0x2222222222222222
'    cmp qword ptr [rdx + 8], rax
'    jne pass
'    movabs rax, 0x3333333333333333
'    cmp qword ptr [rdx + 16], rax
'    jne pass
'    sub rsp, 40
'    movabs rax, 0x4444444444444444
'    lock inc dword ptr [rax]
'    mov ecx, 127
'    movabs rax, 0x5555555555555555
'    call rax
'    xor eax, eax
'    add rsp, 40
'    ret
'  pass:
'    movabs rax, 0x6666666666666666
'    jmp rax
'  .globl outer
'  outer:
'    sub rsp, 40
'    mov ecx, 4711
'    movabs rax, 0x7777777777777777
'    call rax
'    xor ecx, ecx
'    movabs rax, 0x8888888888888888
'    call rax
'    movabs rax, 0x9999999999999999
'    call rax
'    movabs rcx, 0xAAAAAAAAAAAAAAAA
'    mov dword ptr [rcx], eax
'    mov ecx, 4712
'    movabs rax, 0xBBBBBBBBBBBBBBBB
'    call rax
'    xor ecx, ecx
'    movabs rax, 0xCCCCCCCCCCCCCCCC
'    call rax
'    movabs rax, 0xDDDDDDDDDDDDDDDD
'    call rax
'    movabs rcx, 0xEEEEEEEEEEEEEEEE
'    mov dword ptr [rcx + 4], eax
'    xor eax, eax
'    add rsp, 40
'    ret
Private Const MACHINE_CODE As String = "4881FA00000100725848B81111111111111111483902754948B8222222222222222248394208753948B83333333333333333" & _
  "4839421075294883EC2848B84444444444444444F0FF00B97F00000048B85555555555555555FFD031C04883C428C348B8666666666666" & _
  "6666FFE04883EC28B96712000048B87777777777777777FFD031C948B88888888888888888FFD048B89999999999999999FFD048B9AAAA" & _
  "AAAAAAAAAAAA8901B96812000048B8BBBBBBBBBBBBBBBBFFD031C948B8CCCCCCCCCCCCCCCCFFD048B8DDDDDDDDDDDDDDDDFFD048B9EEEE" & _
  "EEEEEEEEEEEE89410431C04883C428C3"
Private Const OUTER As Long = &H6D
Private Const COUNTER As Long = &H800
Private Const RESULT As Long = &H808

Private Code As LongPtr
Private Slot As LongPtr
Private RealFinder As LongPtr
Private HasFunction As Boolean
Private Top As LongPtr
Private Deepest As LongPtr
Private Failed As Long
Private Low As LongPtr
Private High As LongPtr

'Returns the address of a kernel32 function, found by the program's own GetProcAddress (0 when there is none).
Private Function Kernel32Function(ByVal Name As String) As LongPtr
  Dim Bytes() As Byte
  Dim Index As Long
  ReDim Bytes(Len(Name))
  For Index = 1 To Len(Name)
    Bytes(Index - 1) = AscW(Mid$(Name, Index, 1))
  Next Index
  Kernel32Function = GetProcAddress(GetModuleHandleW("kernel32.dll"), VarPtr(Bytes(0)))
End Function

'Returns the ASCII text at Address, up to its 0.
Private Function TextAt(ByVal Address As LongPtr) As String
  Do While (PeekByte(Address) <> 0)
    TextAt = TextAt & Chr$(PeekByte(Address))
    Address = (Address + 1)
  Loop
End Function

'Returns the place in the program's own import table that holds kernel32's GetProcAddress (0 when it has none).
Private Function FinderSlot() As LongPtr
  Dim Base As LongPtr
  Dim Header As LongPtr
  Dim Descriptor As LongPtr
  Dim Names As LongPtr
  Dim Addresses As LongPtr
  Dim Thunk As LongPtr
  Dim Index As Long
  Base = GetModuleHandleNone(0)
  Header = (Base + PeekLong(Base + &H3C))
  'The import directory: the second of the optional header's data directories (PE32+, 112 bytes into it).
  Descriptor = (Base + PeekLong(Header + 24 + 120))
  Do While (PeekLong(Descriptor + 12) <> 0)
    If (LCase$(TextAt(Base + PeekLong(Descriptor + 12))) = "kernel32.dll") Then
      Names = (Base + PeekLong(Descriptor))
      Addresses = (Base + PeekLong(Descriptor + 16))
      Index = 0
      Do
        Thunk = PeekLongPtr(Names + (8 * Index))
        If (Thunk = 0) Then Exit Do
        If (Thunk > 0) Then
          If (TextAt(Base + Thunk + 2) = "GetProcAddress") Then
            FinderSlot = (Addresses + (8 * Index))
            Exit Function
          End If
        End If
        Index = (Index + 1)
      Loop
    End If
    Descriptor = (Descriptor + 20)
  Loop
End Function

'Writes the machine code into executable memory and fills in its addresses and the name it refuses.
Private Function MakeCode() As Boolean
  Dim Index As Long
  Dim Name As String
  Code = VirtualAlloc(0, 4096, &H3000, &H40)
  If (Code = 0) Then Exit Function
  For Index = 0 To ((Len(MACHINE_CODE) \ 2) - 1)
    PokeByte (Code + Index), CByte("&H" & Mid$(MACHINE_CODE, (2 * Index) + 1, 2))
  Next Index
  'The first 24 characters of the name the stand-in refuses, 8 at each of its three comparisons.
  Name = "GetCurrentThreadStackLim"
  For Index = 0 To 7
    PokeByte (Code + &HB + Index), AscW(Mid$(Name, Index + 1, 1))
    PokeByte (Code + &H1A + Index), AscW(Mid$(Name, Index + 9, 1))
    PokeByte (Code + &H2A + Index), AscW(Mid$(Name, Index + 17, 1))
  Next Index
  RealFinder = Kernel32Function("GetProcAddress")
  PokeLongPtr (Code + &H3E), (Code + COUNTER)
  PokeLongPtr (Code + &H50), Kernel32Function("SetLastError")
  PokeLongPtr (Code + &H63), RealFinder
  PokeLongPtr (Code + &H78), Kernel32Function("SetLastError")
  PokeLongPtr (Code + &H86), AddressOf Quiet
  PokeLongPtr (Code + &H92), Kernel32Function("GetLastError")
  PokeLongPtr (Code + &H9E), (Code + RESULT)
  PokeLongPtr (Code + &HAF), Kernel32Function("SetLastError")
  PokeLongPtr (Code + &HBD), AddressOf Quiet
  PokeLongPtr (Code + &HC9), Kernel32Function("GetLastError")
  PokeLongPtr (Code + &HD5), (Code + RESULT)
  MakeCode = True
End Function

'Puts the stand-in (On) or the real GetProcAddress back (not On) into the import table.
Private Function SetFinder(ByVal OnOff As Boolean) As Boolean
  Dim Old As Long
  Dim Dummy As Long
  If (VirtualProtect(Slot, 8, &H4, Old) = 0) Then Exit Function
  If OnOff Then PokeLongPtr Slot, Code Else PokeLongPtr Slot, RealFinder
  Call VirtualProtect(Slot, 8, Old, Dummy)
  SetFinder = True
End Function

'Calls itself until a call does not fit; notes the deepest place on the stack it reached.
Private Sub Dive()
  Dim Here As Long
  If (Deepest = 0) Then Deepest = VarPtr(Here)
  If (VarPtr(Here) < Deepest) Then Deepest = VarPtr(Here)
  Dive
End Sub

'Gives the running thread's stack limits in Low and High: GetCurrentThreadStackLimits, or the thread's environment
'block read by the program's own code where Windows has none.
Private Sub ThreadLimits()
  Dim TebLow As LongPtr
  Dim TebHigh As LongPtr
  If HasFunction Then
    GetCurrentThreadStackLimits Low, High
  Else
    Asm
      mov rax, qword ptr gs:[0x1478]
      mov TebLow, rax
      mov rax, qword ptr gs:[0x8]
      mov TebHigh, rax
    End Asm
    Low = TebLow
    High = TebHigh
  End If
End Sub

'A thread's procedure: dives until error 28 and notes the thread's real limits.
Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim Mark As Long
  Top = VarPtr(Mark)
  Deepest = 0
  On Error Resume Next
  Dive
  Failed = Err.Number
  On Error GoTo 0
  ThreadLimits
  Worker = 0
End Function

'The procedure the outside code calls back: does nothing.
Private Function Quiet(ByVal Param As LongPtr) As LongPtr
  Quiet = 0
End Function

'Runs a thread with 2 MB of stack reserved from Start and waits for it. The program commits 1 MB of a stack at its start
'(its header), so the lowest address of the stack (0x1478 in the environment block) and the lowest committed one (0x10)
'differ, and a fallback that read the wrong one would set another limit.
Private Sub RunThread(ByVal Start As LongPtr)
  Dim Thread As LongPtr
  'STACK_SIZE_PARAM_IS_A_RESERVATION (&H10000).
  Thread = CreateThread(0, 2097152, Start, 0, &H10000, 0)
  Call WaitForSingleObject(Thread, 60000)
  Call CloseHandle(Thread)
End Sub

'Runs Worker on a thread of its own and writes whether its dive stopped at the limit the start-up code must give it:
'the lowest address of its stack and a quarter of the stack above it (within a frame of Dive: its local can lie a little
'below the limit, which a call's frame address is checked against).
Private Sub DiveThread(ByVal Title As String)
  Dim Limit As LongPtr
  RunThread AddressOf Worker
  Limit = (Low + ((High - Low) \ 4))
  Console.WriteLine Title & ": error " & CStr(Failed) & ", stopped at the limit " & CStr(Abs(Deepest - Limit) < 4096)
End Sub

'Runs the outside code on a thread of its own and writes the last errors it read after its two callbacks (4711 set
'before the first, which makes the thread's context, 4712 before the second).
Private Sub OuterThread(ByVal Title As String)
  PokeLong (Code + RESULT), 0
  PokeLong (Code + RESULT + 4), 0
  RunThread (Code + OUTER)
  Console.WriteLine Title & ": last error after the first callback " & CStr(PeekLong(Code + RESULT)) & ", after the second " & CStr(PeekLong(Code + RESULT + 4))
End Sub

Function Main() As Long
  Dim TebLow As LongPtr
  Dim TebHigh As LongPtr
  Console.Show
  'Found now, before the stand-in is in place.
  HasFunction = (Kernel32Function("GetCurrentThreadStackLimits") <> 0)
  If HasFunction Then
    GetCurrentThreadStackLimits Low, High
    Asm
      mov rax, qword ptr gs:[0x1478]
      mov TebLow, rax
      mov rax, qword ptr gs:[0x8]
      mov TebHigh, rax
    End Asm
    Console.WriteLine "main thread: environment block = GetCurrentThreadStackLimits " & CStr((TebLow = Low) And (TebHigh = High))
  Else
    Console.WriteLine "main thread: no GetCurrentThreadStackLimits"
  End If
  Slot = FinderSlot()
  If (Slot = 0) Then
    Console.WriteLine "no GetProcAddress in the import table"
    Main = 1
    Exit Function
  End If
  If Not MakeCode() Then
    Console.WriteLine "no memory for the machine code"
    Main = 1
    Exit Function
  End If
  OuterThread "the system's lookup"
  DiveThread "the system's lookup"
  If Not SetFinder(True) Then
    Console.WriteLine "the import table cannot be written"
    Main = 1
    Exit Function
  End If
  OuterThread "lookup refused by the stand-in"
  DiveThread "lookup refused by the stand-in"
  Call SetFinder(False)
  Console.WriteLine "lookups the stand-in refused: " & CStr(PeekLong(Code + COUNTER))
End Function
