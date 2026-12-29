Attribute VB_Name = "AoFail"
Option Explicit
' Step 4.10 (compiler/DESIGN.md "AddressOf"): an unhandled error in a callback ends the program as in an event procedure: the message, exit code 1.

#If Win32 Then
Private Declare Sub qsort Lib "msvcrt" (ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
#Else
Private Declare Sub qsort Lib "libc.so.6" (ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
#End If

Private Calls As Long

Private Function Cmp(ByRef A As Long, ByRef B As Long) As Long
    Calls = Calls + 1
    Console.WriteLine "compare " & Calls
    If Calls = 2 Then
        Err.Raise 5
    End If
    Cmp = A - B
End Function

Sub Main(): Console.Show
    Dim v(3) As Long
    v(0) = 4: v(1) = 3: v(2) = 2: v(3) = 1
    Console.WriteLine "before"
    qsort VarPtr(v(0)), 4, 4, AddressOf Cmp
    Console.WriteLine "after"
End Sub
