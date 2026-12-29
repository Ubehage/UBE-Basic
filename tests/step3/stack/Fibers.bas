Attribute VB_Name = "Fibers"
' Code on other stacks: a fiber has its own limit.
Option Console
Option Explicit
Private Declare Function ConvertThreadToFiber Lib "kernel32" (ByVal P As LongPtr) As LongPtr
Private Declare Function CreateFiber Lib "kernel32" (ByVal Size As LongPtr, ByVal Entry As LongPtr, ByVal P As LongPtr) As LongPtr
Private Declare Sub SwitchToFiber Lib "kernel32" (ByVal F As LongPtr)
Private Declare Function MessageBoxW Lib "user32" (ByVal H As LongPtr, ByVal T As LongPtr, ByVal C As LongPtr, ByVal K As Long) As Long
Private First As LongPtr
Private Function Down(ByVal S As String, ByRef N As Long) As String
    N = N + 1
    Down = Down(Left$(S, 3) & N, N) & "x"
End Function
Private Sub Run(ByVal P As LongPtr)
    Dim n As Long, s As String, k As Long
    On Error Resume Next
    Do
        For k = 1 To 3
            n = 0: Err.Clear
            s = Down("a", n)
            Console.WriteLine "fiber " & P & ": " & Err.Number & " " & (n > 1000)
        Next
        SwitchToFiber First
    Loop
End Sub
Sub Main(): Console.Show
    Dim f(1 To 2) As LongPtr, k As Long, n As Long, s As String
    First = ConvertThreadToFiber(0)
    For k = 1 To 2: f(k) = CreateFiber(1048576, AddressOf Run, k): Next
    For k = 1 To 4: SwitchToFiber f(1 + k Mod 2): Next
    On Error Resume Next
    s = Down("a", n)
    Console.WriteLine "main " & Err.Number & " " & (n > 10000)
End Sub
