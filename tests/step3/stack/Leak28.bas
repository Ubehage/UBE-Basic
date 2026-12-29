Attribute VB_Name = "Leak28"
' Memory after many caught errors 28 is what it was after a few.
Option Console
Option Explicit
Private Type T
    S As String
    V As Variant
End Type
#If Win64 Then
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function K32GetProcessMemoryInfo Lib "kernel32" (ByVal H As LongPtr, ByVal P As LongPtr, ByVal N As Long) As Long
Private Function Used() As LongLong
    Dim a(0 To 9) As LongLong, r As Long
    r = K32GetProcessMemoryInfo(GetCurrentProcess(), VarPtr(a(0)), 80)
    Used = a(7) \ 1024
End Function
#Else
Private Declare Function mallinfo2 Lib "libc.so.6" (ByVal Out As LongPtr) As LongPtr
Private Function Used() As LongLong
    Dim a(0 To 9) As LongLong, r As LongPtr
    r = mallinfo2(VarPtr(a(0)))
    Used = (a(7) + a(4)) \ 1024
End Function
#End If
Private Function Down(ByVal S As String, ByVal V As Variant, ByRef A() As T, ByVal C As Collection, ByVal N As Long) As Variant
    Dim b() As T, k As New Collection, f As String * 300, w As Variant
    ReDim b(0 To 2)
    b(0).S = Left$(S, 4) & N
    b(1).V = Array(N, b(0).S)
    k.Add b(0).S
    f = S
    w = V
    With b(2)
        .S = "with"
        Down = Array(Down(b(0).S, Array(1, "x"), b, k, N + 1), 5)
    End With
End Function
Sub Main(): Console.Show
    Dim i As Long, a(0 To 0) As T, m As LongLong, v As Variant, c As New Collection
    On Error Resume Next
    For i = 1 To 60
        Err.Clear
        v = Down("abc", 1, a, c, 1)
        If Err.Number <> 28 Then Console.WriteLine "error " & Err.Number
        If i = 10 Then m = Used()
    Next
    m = Used() - m
    Console.WriteLine "grown by less than 200 KB: " & (m < 200)
    If m >= 200 Then Console.WriteLine m
End Sub
