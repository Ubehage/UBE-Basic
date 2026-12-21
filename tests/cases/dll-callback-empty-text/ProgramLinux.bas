Attribute VB_Name = "Program"
Option Explicit

'Linux's version: the C library's bsearch calls the procedure back while it holds G ByRef (its key; CallWindowProcW's
'place), pthread_create and pthread_join start and wait for the threads and give back their result (CreateThread,
'WaitForSingleObject and GetExitCodeThread's place), the C library's memset and strlen are msvcrt's.

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long
Private Declare Function Fill Lib "libc.so.6" Alias "memset" (ByVal Dst As String, ByVal Value As Long, ByVal Length As LongPtr) As LongPtr
Private Declare Function Bytes Lib "libc.so.6" Alias "strlen" (ByVal Text As String) As LongPtr

Private G As String
Private Nested As Long

'Called back by bsearch while it holds G ByRef: the DLL has the call's own empty text then (in its stage since
'0.0.288; G keeps ""). It calls another DLL with "" (which gets an empty text of its own, written past its end), then
'assigns to G.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  'memset gives back the address it was given: an empty text of the call's own, never the shared one.
  If (Fill("", 120, 6) = StrPtr("")) Then Nested = (Nested + 1)
  If ((Bytes("") <> 0) Or (Len(G) <> 0)) Then Nested = (Nested + 1)
  G = "abc"
  Proc = 1
End Function

'The same calls on a thread of its own.
Function Worker(ByVal P As LongPtr) As LongPtr
  Dim I As Long
  For I = 1 To 20
    G = ""
    Call CallS(G, 0, 1, 8, AddressOf Proc)
  Next I
  Worker = 0
End Function

'Two threads at once write past the end of "" given to a DLL, 2000 times each; every "" must still read as empty.
Function Writer(ByVal P As LongPtr) As LongPtr
  Dim I As Long, S As String, Bad As Long
  For I = 1 To 2000
    S = ""
    Call Fill(S, 120, 6)
    Call Fill("", 120, 6)
    If (Bytes("") <> 0) Then Bad = (Bad + 1)
  Next I
  Writer = Bad
End Function

'A callback assigns to a String that the running DLL call holds ByRef, on the main thread and on others; the
'String's memory is never handed back twice (it crashed in 0.0.287 before the second review).
Sub Main()
  Dim H As LongPtr, H2 As LongPtr, I As Long, T As String, B As LongPtr, B2 As LongPtr, R As LongPtr
  Console.Show
  For I = 1 To 20
    G = ""
    Call CallS(G, 0, 1, 8, AddressOf Proc)
  Next I
  Console.WriteLine "main thread [" & G & "] nested " & CStr(Nested)
  For I = 1 To 3
    Call pthread_create(H, 0, AddressOf Worker, 0)
    Console.WriteLine "wait " & CStr(pthread_join(H, R))
  Next I
  Console.WriteLine "threads [" & G & "] nested " & CStr(Nested)
  B = -1
  B2 = -1
  Call pthread_create(H, 0, AddressOf Writer, 0)
  Call pthread_create(H2, 0, AddressOf Writer, 0)
  Console.WriteLine "writers " & CStr(pthread_join(H, B)) & " " & CStr(pthread_join(H2, B2)) & " strlen " & CStr(Bytes(""))
  Console.WriteLine "writers found " & CStr(B) & " " & CStr(B2) & " damaged"
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "end [" & G & "]"
End Sub
