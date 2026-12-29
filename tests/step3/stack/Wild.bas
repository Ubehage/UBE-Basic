Attribute VB_Name = "Wild"
Option Console
#If Win64 Then
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal D As LongPtr, ByVal S As LongPtr, ByVal N As LongPtr)
#Else
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memmove" (ByVal D As LongPtr, ByVal S As LongPtr, ByVal N As LongPtr)
#End If
Sub Main(): Console.Show
 Console.WriteLine "before"
 CopyMemory 1, 2, 4
 Console.WriteLine "after"
End Sub
