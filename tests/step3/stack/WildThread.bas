Attribute VB_Name = "WildThread"
Option Console
' Faults on several threads at once: one message.
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal D As LongPtr, ByVal S As LongPtr, ByVal N As LongPtr)
Private Sub Bad()
 Dim s As String
 s = "keep" & 1
 CopyMemory VarPtr(s) And 65535, 2, 4
End Sub
Sub Main(): Console.Show
 Dim i As Long
 For i = 1 To 8
  CallNew Bad()
 Next
End Sub
