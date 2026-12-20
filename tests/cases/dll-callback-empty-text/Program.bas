Attribute VB_Name = "Program"
Option Explicit

Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, S As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CreateThread Lib "kernel32" (ByVal Attributes As LongPtr, ByVal Size As LongPtr, ByVal Start As LongPtr, ByVal Parameter As LongPtr, ByVal Flags As Long, ByVal Id As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long
Private Declare Function GetExitCodeThread Lib "kernel32" (ByVal Handle As LongPtr, Code As Long) As Long
Private Declare Function Fill Lib "msvcrt" Alias "memset" (ByVal Dst As String, ByVal Value As Long, ByVal Length As LongPtr) As LongPtr
Private Declare Function Bytes Lib "msvcrt" Alias "strlen" (ByVal Text As String) As LongPtr

Private G As String
Private Nested As Long

'Called back by CallWindowProcW while it holds G ByRef: G holds the call's own empty text then. It calls another
'DLL with "" (which gets an empty text of its own, written past its end), then assigns to G, which frees the empty text G held:
'one of length 0, which is never given back to the system.
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  'memset gives back the address it was given: an empty text of the call's own, never the shared one.
  If (Fill("", 120, 6) = StrPtr("")) Then Nested = (Nested + 1)
  If ((Bytes("") <> 0) Or (Len(G) <> 0)) Then Nested = (Nested + 1)
  G = "abc"
  Proc = 1
End Function

'The same calls on a thread of its own.
Function Worker(ByVal P As LongPtr) As Long
  Dim I As Long
  For I = 1 To 20
    G = ""
    Call CallS(AddressOf Proc, 0, 1, G, 0)
  Next I
  Worker = 0
End Function

'Two threads at once write past the end of "" given to a DLL, 2000 times each; every "" must still read as empty.
Function Writer(ByVal P As LongPtr) As Long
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
  Dim H As LongPtr, H2 As LongPtr, I As Long, T As String, B As Long, B2 As Long
  Console.Show
  For I = 1 To 20
    G = ""
    Call CallS(AddressOf Proc, 0, 1, G, 0)
  Next I
  Console.WriteLine "main thread [" & G & "] nested " & CStr(Nested)
  For I = 1 To 3
    H = CreateThread(0, 0, AddressOf Worker, 0, 0, 0)
    Console.WriteLine "wait " & CStr(WaitForSingleObject(H, 10000))
    Call CloseHandle(H)
  Next I
  Console.WriteLine "threads [" & G & "] nested " & CStr(Nested)
  H = CreateThread(0, 0, AddressOf Writer, 0, 0, 0)
  H2 = CreateThread(0, 0, AddressOf Writer, 0, 0, 0)
  Console.WriteLine "writers " & CStr(WaitForSingleObject(H, 10000)) & " " & CStr(WaitForSingleObject(H2, 10000)) & " strlen " & CStr(Bytes(""))
  B = -1
  B2 = -1
  Call GetExitCodeThread(H, B)
  Call GetExitCodeThread(H2, B2)
  Console.WriteLine "writers found " & CStr(B) & " " & CStr(B2) & " damaged"
  Call CloseHandle(H)
  Call CloseHandle(H2)
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "end [" & G & "]"
End Sub
