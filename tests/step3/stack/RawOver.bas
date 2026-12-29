Attribute VB_Name = "RawOver"
Option Console
' All of the stack is used by code that does not look at the limit: Windows' sort calling itself through a callback is checked, so
' this one moves the stack pointer down itself.
Sub Main(): Console.Show
 Console.WriteLine "before"
 Asm
  again:
   push rax
   jmp again
 End Asm
End Sub
