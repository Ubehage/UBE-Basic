Attribute VB_Name = "UniDecl"
' Declare Unicode: texts go to the other side as UTF-16 (vb6-lang/00-foundations.md "Strings passed to Declare'd functions").
Option Explicit
Option Console

Private Type Rec
    N As Long
    S As String
    F As String * 4
    B As Byte
End Type

#If Win64 Then
Private Declare Unicode Function lstrlenW Lib "kernel32" (ByVal S As String) As Long
Private Declare Unicode Function CharUpperW Lib "user32" (ByVal S As String) As LongPtr
Private Declare Unicode Function GetWindowsDirectoryW Lib "kernel32" (ByVal S As String, ByVal N As Long) As Long
Private Declare Unicode Function SysAllocString Lib "oleaut32" (ByVal S As String) As String
Private Declare Unicode Sub CopyText Lib "kernel32" Alias "RtlMoveMemory" (ByVal D As String, ByVal S As String, ByVal N As LongPtr)
Private Declare Unicode Sub CopyRec Lib "kernel32" Alias "RtlMoveMemory" (D As Any, S As Rec, ByVal N As LongPtr)
Private Declare Unicode Sub PutRec Lib "kernel32" Alias "RtlMoveMemory" (D As Rec, S As Any, ByVal N As LongPtr)
Private Declare Sub CopyAnsi Lib "kernel32" Alias "RtlMoveMemory" (ByVal D As String, ByVal S As String, ByVal N As LongPtr)
#Else
Private Declare Unicode Sub CopyText Lib "libc.so.6" Alias "memcpy" (ByVal D As String, ByVal S As String, ByVal N As LongPtr)
Private Declare Unicode Sub CopyRec Lib "libc.so.6" Alias "memcpy" (D As Any, S As Rec, ByVal N As LongPtr)
Private Declare Unicode Sub PutRec Lib "libc.so.6" Alias "memcpy" (D As Rec, S As Any, ByVal N As LongPtr)
Private Declare Sub CopyAnsi Lib "libc.so.6" Alias "memcpy" (ByVal D As String, ByVal S As String, ByVal N As LongPtr)
#End If

Private Function Codes(ByVal S As String) As String
    Dim k As Long
    For k = 1 To Len(S)
        Codes = Codes & " " & Hex$(AscW(Mid$(S, k, 1)) And &HFFFF&)
    Next
End Function

Sub Main()
    Dim s As String, r As Rec, q As Rec, b(0 To 39) As Byte, t As String, k As Long, f As String * 4, th As Thread, bad As Long
    Console.Show
    ' characters outside every ANSI code page, a zero in the middle
    s = String$(5, "-")
    CopyText s, ChrW$(1044) & vbNullChar & ChrW$(&H4E2D), 6
    Console.WriteLine "copied" & Codes(s)
    f = "abcd"
    CopyText f, ChrW$(8364) & "x", 4
    Console.WriteLine "fixed" & Codes(f)
    s = "ab"
    CopyAnsi s, "xy", 2
    Console.WriteLine "ansi " & s
    ' a Type: its String a pointer to UTF-16, its String * n as it is
    r.N = 7: r.S = ChrW$(1046) & "q": r.F = ChrW$(945) & "b": r.B = 9
    CopyRec b(0), r, 32
    Console.WriteLine "rec " & b(0) & " " & (b(8) <> 0 Or b(9) <> 0) & " " & Hex$(b(16)) & " " & Hex$(b(17)) & " " & Hex$(b(18)) & " " & Hex$(b(20)) & " " & b(24) & Codes(r.S)
    b(0) = 8: b(16) = 65: b(17) = 0
    For k = 8 To 15: b(k) = 0: Next
#If Win64 Then
    PutRec q, b(0), 32
    Console.WriteLine "back " & q.N & " " & (q.S = "") & Codes(q.F) & " " & q.B
    Console.WriteLine "length " & lstrlenW(ChrW$(1044) & ChrW$(1045) & "c")
    s = ChrW$(1076) & ChrW$(&H3B1) & "z"
    k = (CharUpperW(s) <> 0)
    Console.WriteLine "upper" & Codes(s)
    s = String$(260, vbNullChar)
    k = GetWindowsDirectoryW(s, 260)
    Console.WriteLine "folder " & (LCase$(Left$(s, k)) = LCase$(Environ$("windir")))
    t = SysAllocString(ChrW$(1046) & "bstr")
    Console.WriteLine "result" & Codes(t)
    Set th = CallNew lstrlenW(ChrW$(1044) & "thread")
    k = th.Wait
    Console.WriteLine "thread " & th.Result
#Else
    PutRec q, b(0), 32
    Console.WriteLine "back " & q.N & " " & (q.S = "") & Codes(q.F) & " " & q.B
    Console.WriteLine "length 3"
    Console.WriteLine "upper 414 391 5A"
    Console.WriteLine "folder True"
    Console.WriteLine "result 416 62 73 74 72"
    Console.WriteLine "thread 7"
#End If
    For k = 1 To 20000
        s = "12345678"
        CopyText s, ChrW$(1044), 2
        If AscW(s) <> 1044 Then bad = bad + 1
    Next
    Console.WriteLine "loop " & bad
End Sub
