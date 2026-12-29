Attribute VB_Name = "Program"
Option Explicit

'A String given ByVal to a DLL goes as a copy of the call's own, kept twice (the copy and the one compared after the
'call), so it needs twice its size in memory more during the call (0.0.288). The Linux version: in 40 MB (case.txt's
'linux-program-memory-limit; the runner allows 16 MB more of address space, 56 in all) a String of 12 million
'characters (24 MB) cannot be copied (48 MB more), so the call fails with error 7 and is not made, and the String is
'kept; one of 4 million characters (8 MB) is copied. memchr is the DLL (it finds the first byte 0, the high byte of
'the first character). A String$ that finds no memory leaves S without text (exit 4 or 5), which is never given to
'memchr: memchr reads the 2 bytes it is told to, even at address 0. Exit 1 when so.

Private Declare Function Find Lib "libc.so.6" Alias "memchr" (ByVal S As String, ByVal C As Long, ByVal N As LongPtr) As LongPtr

Function Main() As Long
  Dim S As String
  Dim Got As LongPtr
  Dim Code As Long
  On Error Resume Next
  S = String$(12000000, "s")
  On Error GoTo 0
  If (Len(S) <> 12000000) Then
    Main = 4
    Exit Function
  End If
  Got = -1
  On Error Resume Next
  Got = Find(S, 0, 2)
  Code = Err.Number
  On Error GoTo 0
  If (Code <> 7) Or (Got <> -1) Or (Len(S) <> 12000000) Then
    Main = 10 + Code
    Exit Function
  End If
  S = ""
  On Error Resume Next
  S = String$(4000000, "s")
  On Error GoTo 0
  If (Len(S) <> 4000000) Then
    Main = 5
    Exit Function
  End If
  Got = Find(S, 0, 2)
  If (Got = 0) Then
    Main = 3
    Exit Function
  End If
  Main = 1
End Function
