Attribute VB_Name = "Worker"
'The procedure each thread runs (perthread-threads): it reads its PerThread variables (a new thread's are empty),
'sets them, keeps an object in one (it ends when the thread ends), calls itself back on its own thread (the same
'context: it sees the thread's values), goes too deep (error 28 on its own stack, no crash) and divides by 0
'(error 11 in its own Err). One thread at a time: the main thread waits for it.
Option Explicit

Public PerThread Count As Long
Public PerThread Text As String
Private PerThread Holder As Class1
Private PerThread Levels As Long
Public Seen As String
Public Ended As String
Public Report As String

'Calls the address of a procedure with two whole numbers, as the system would (Windows x64 and System V both).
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

Private Function Again(ByVal A As LongLong, ByVal B As LongLong) As LongLong
  Again = Count
End Function

Private Function Deep(ByVal N As Long) As Long
  Levels = N
  Deep = 1 + Deep(N + 1)
End Function

Public Function Work(ByVal Param As LongPtr) As LongPtr
  'Its errors stay on its thread: one that left Work would end the program (0.0.300).
  On Error Resume Next
  Dim Zero As Long
  Dim Result As Long
  Seen = Count & " [" & Text & "] " & (Holder Is Nothing)
  Count = CLng(Param)
  Text = "worker" & Param
  Set Holder = New Class1
  Holder.Name = Text
  Result = Deep(1)
  Report = "again " & CallWhole(AddressOf Again, 0, 0) & " deep " & (Levels > 1000) & " " & Err.Number
  Err.Clear
  Result = 1 \ Zero
  Report = Report & " err " & Err.Number
  Work = Param * 2
End Function
