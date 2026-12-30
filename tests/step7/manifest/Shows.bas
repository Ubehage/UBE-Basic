Attribute VB_Name = "Shows"
' Says which settings of its manifest Windows has given the program, and what files and Declares do with the code page.
Option Explicit

Private Declare Function GetACP Lib "kernel32" () As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function OpenProcessToken Lib "advapi32" (ByVal hProcess As LongPtr, ByVal Access As Long, ByRef hToken As LongPtr) As Long
Private Declare Function GetTokenInformation Lib "advapi32" (ByVal hToken As LongPtr, ByVal Kind As Long, ByRef Info As Long, ByVal Size As Long, ByRef Needed As Long) As Long
Private Declare Function GetThreadDpiAwarenessContext Lib "user32" () As LongPtr
Private Declare Function AreDpiAwarenessContextsEqual Lib "user32" (ByVal A As LongPtr, ByVal B As LongPtr) As Long
Private Declare Function RtlAreLongPathsEnabled Lib "ntdll" () As Byte
Private Declare Function GetVersionExA Lib "kernel32" (ByRef Info As Long) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal s As String) As Long
Private Declare Function LoadLibraryW Lib "kernel32" (ByVal Name As LongPtr) As LongPtr
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal Name As String) As LongPtr

Private Function Token(ByVal Kind As Long) As Long
    Dim h As LongPtr, n As Long
    OpenProcessToken GetCurrentProcess(), 8, h
    GetTokenInformation h, Kind, Token, 4, n
End Function

Private Function Aware() As String
    Dim k As Long
    For k = 1 To 5
        If AreDpiAwarenessContextsEqual(GetThreadDpiAwarenessContext(), -k) Then Aware = Choose(k, "unaware", "system", "perMonitor", "perMonitorV2", "unaware, scaled by GDI")
    Next
End Function

Sub Main()
    Dim v(0 To 68) As Long, f As Integer, s As String, r As String * 4, b(0 To 3) As Byte, path As String
    v(0) = 148
    GetVersionExA v(0)
    path = Environ$("TEMP") & "\ube-manifest.txt"
    f = FreeFile
    b(0) = 230: b(1) = 248: b(2) = 229: b(3) = 33
    Open path For Binary As #f
    Put #f, , b
    Close #f
    Open path For Input As #f
    Line Input #f, s
    Close #f
    Open path For Binary As #f
    Get #f, , r
    Close #f
    Kill path
    Console.Show
    Console.WriteLine "common controls 6: " & (GetProcAddress(LoadLibraryW(StrPtr("comctl32.dll")), "TaskDialogIndirect") <> 0)
    Console.WriteLine "elevated: " & Token(20) & ", virtual folders: " & Token(24) & ", UIAccess: " & Token(26)
    Console.WriteLine "dpi: " & Aware()
    Console.WriteLine "long paths: " & RtlAreLongPathsEnabled()
    Console.WriteLine "Windows says: " & v(1) & "." & v(2)
    Console.WriteLine "code page: " & GetACP() & ", bytes of a Declare's three letters: " & lstrlenA(ChrW$(230) & ChrW$(248) & ChrW$(229))
    Console.WriteLine "an old file: " & (s = ChrW$(230) & ChrW$(248) & ChrW$(229) & "!") & ", a record: " & (r = ChrW$(230) & ChrW$(248) & ChrW$(229) & "!")
End Sub
