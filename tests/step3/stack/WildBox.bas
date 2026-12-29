Attribute VB_Name = "WildBox"
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal D As LongPtr, ByVal S As LongPtr, ByVal N As LongPtr)
Sub Main()
 CopyMemory 1, 2, 4
End Sub
