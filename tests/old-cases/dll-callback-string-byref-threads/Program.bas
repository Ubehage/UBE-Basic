Attribute VB_Name = "Program"
Option Explicit

'A callback on a thread of its own assigns to a String that the running DLL call holds ByRef (0.0.288): three
'threads one after the other on the same String, then two at once, each on a String of its own.

Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, S As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CreateThread Lib "kernel32" (ByVal Attributes As LongPtr, ByVal Size As LongPtr, ByVal Start As LongPtr, ByVal Parameter As LongPtr, ByVal Flags As Long, ByVal Id As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long
Private Declare Function GetExitCodeThread Lib "kernel32" (ByVal Handle As LongPtr, Code As Long) As Long

Private G As String
Private G1 As String
Private G2 As String

'Called back while CallWindowProcW holds G ByRef.
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  G = "abc"
  Proc = 1
End Function

'Called back while CallWindowProcW holds G1 ByRef: it gives 1 when G1 is not the String the round gave it.
Function Proc1(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  If (G1 <> String$(Message, "a")) Then Proc1 = 1
  G1 = String$((Message + 1), "b")
End Function

'Called back while CallWindowProcW holds G2 ByRef: as Proc1.
Function Proc2(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  If (G2 <> String$(Message, "c")) Then Proc2 = 1
  G2 = String$((Message + 1), "d")
End Function

'Twenty rounds on G.
Function Worker(ByVal P As LongPtr) As Long
  Dim I As Long
  For I = 1 To 20
    G = String$(I, "q")
    Call CallS(AddressOf Proc, 0, 1, G, 0)
  Next I
End Function

'Rounds on G1 (P 1) or G2 (P 2): its exit code counts the rounds whose callback or result was wrong.
Function Pair(ByVal P As LongPtr) As Long
  Dim I As Long
  Dim Bad As Long
  For I = 1 To 3000
    If (P = 1) Then
      G1 = String$((I Mod 9), "a")
      If (CallS(AddressOf Proc1, 0, (I Mod 9), G1, 0) <> 0) Then Bad = (Bad + 1)
      If (G1 <> String$(((I Mod 9) + 1), "b")) Then Bad = (Bad + 1)
    Else
      G2 = String$((I Mod 9), "c")
      If (CallS(AddressOf Proc2, 0, (I Mod 9), G2, 0) <> 0) Then Bad = (Bad + 1)
      If (G2 <> String$(((I Mod 9) + 1), "d")) Then Bad = (Bad + 1)
    End If
  Next I
  Pair = Bad
End Function

Sub Main()
  Dim H As LongPtr
  Dim H1 As LongPtr
  Dim H2 As LongPtr
  Dim I As Long
  Dim C1 As Long
  Dim C2 As Long
  Dim T As String
  Console.Show
  For I = 1 To 3
    H = CreateThread(0, 0, AddressOf Worker, 0, 0, 0)
    Console.WriteLine "wait " & CStr(WaitForSingleObject(H, 10000))
    Call CloseHandle(H)
  Next I
  Console.WriteLine "one after the other [" & G & "]"
  H1 = CreateThread(0, 0, AddressOf Pair, 1, 0, 0)
  H2 = CreateThread(0, 0, AddressOf Pair, 2, 0, 0)
  Console.WriteLine "wait " & CStr(WaitForSingleObject(H1, 20000)) & " " & CStr(WaitForSingleObject(H2, 20000))
  C1 = 99
  C2 = 99
  Call GetExitCodeThread(H1, C1)
  Call GetExitCodeThread(H2, C2)
  Call CloseHandle(H1)
  Call CloseHandle(H2)
  Console.WriteLine "at once wrong " & CStr(C1) & " " & CStr(C2) & " [" & G1 & "] [" & G2 & "]"
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "end [" & G & "]"
End Sub
