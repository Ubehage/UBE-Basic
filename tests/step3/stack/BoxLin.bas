Attribute VB_Name = "BoxLin"
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memmove" (ByVal D As LongPtr, ByVal S As LongPtr, ByVal N As LongPtr)
Private Sub Raw()
 Asm
  again:
   push rax
   jmp again
 End Asm
End Sub
Sub Main()
 Dim w As Single
 w = Screen.Width
 If Command$ = "raw" Then Raw
 CopyMemory 1, 2, 4
End Sub
