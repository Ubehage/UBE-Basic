' Copy this file to 10_asm.bas and build that. Expected: it writes "16 16" and 4, as under this name.
' Now: clang fails with "unknown token in expression" at the line that stores in the module variable Total,
' because the module's name (from the file's name) starts with a digit.
Option Console
Private Const K = 6
Private Total As LongLong
Function Tw(ByVal n As LongLong) As LongLong
Dim r As LongLong
Asm
    mov rax, n
    lea rax, [rax + rax]
    add rax, K
    mov r, rax
    mov Total, rax
End Asm
Tw = r
End Function
Sub By(n As Long)
Asm
    add n, 1
End Asm
End Sub
Sub Main()
Dim i As Long
Console.Show
Console.WriteLine Tw(5) & " " & Total
i = 3: By i: Console.WriteLine i
End Sub
