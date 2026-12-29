Attribute VB_Name = "AnyArrays"
Option Explicit
Private Declare Function GetDim Lib "oleaut32" Alias "SafeArrayGetDim" (ByVal p As LongPtr) As Long
Private Declare Sub CopyMem Lib "kernel32" Alias "RtlMoveMemory" (d() As Any, s() As Any, ByVal n As LongPtr)
Private Declare Sub CopyP Lib "kernel32" Alias "RtlMoveMemory" (d As Any, s() As Any, ByVal n As LongPtr)
Private Declare Function Ub Lib "oleaut32" Alias "SafeArrayGetElemsize" (ByVal p As LongPtr) As Long
Sub Main()
    Dim x() As Long, st(3) As String, p As LongPtr, d(4) As Double
    Console.Show
    ReDim x(1, 2)
    CopyP p, x, 8
    Console.WriteLine "got " & (p <> 0)
    CopyP p, st, 8
    Console.WriteLine "got " & (p <> 0)
    CopyP p, d, 8
    Console.WriteLine "got " & (p <> 0)
End Sub
