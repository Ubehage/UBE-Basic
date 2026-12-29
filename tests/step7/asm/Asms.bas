Attribute VB_Name = "Asms"
Option Explicit
Option Console
' Asm ... End Asm. Win64 and Linux.
Private Const ADDEND As Long = 7
Private Enum Kinds
    KindA = 3
End Enum
Private Gl As LongLong
Private Table(1 To 4) As Long
Private PerThread Mine As Long
Private Dbl As Double
Private Fails As Long
Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    If Not Ok Then Fails = Fails + 1
    Console.WriteLine IIf(Ok, "ok   ", "FAIL ") & What
End Sub
Private Function Sum(ByVal A As Long, ByRef B As Long) As Long
    Dim r As Long
    Asm
        mov eax, A
        add eax, B
        add B, 1        ' the target of a ByRef parameter
        mov r, eax      ; the assembler's comment
    End Asm
    Sum = r
End Function
Private Function DivWide(ByVal Hi As LongLong, ByVal Lo As LongLong, ByVal D As LongLong, ByRef Rest As LongLong) As LongLong
    Dim q As LongLong
    Asm
        mov rdx, Hi
        mov rax, Lo
        div D
        mov q, rax
        mov Rest, rdx
    End Asm
    DivWide = q
End Function
Private Function Bytes(ByRef S As String) As Long
    ' counts the "a" of a String
    Dim n As Long, p As LongPtr, c As LongPtr
    p = StrPtr(S): c = Len(S)
    Asm Uses rsi, rbx
        mov rsi, p
        mov rcx, c
        xor ebx, ebx
        test rcx, rcx
        jz Done
    Again: cmp word ptr [rsi], &H61
        jne skip
        inc ebx
    skip:
        add rsi, 2
        dec rcx
        jnz again
    Done:
        mov n, ebx
    End Asm
    Bytes = n
End Function
Private Function Twice(ByVal D As Double) As Double
    Dim r As Double
    Asm Uses xmm7
        movsd xmm7, D
        addsd xmm7, xmm7
        movsd r, xmm7
    End Asm
    Twice = r
End Function
Private Function Everything() As Long
    Dim i As Long, s As Long
    For i = 1 To 100
        Asm SaveAll
            mov rbx, -1
            mov rsi, -1
            mov rdi, -1
            mov r12, -1
            mov r13, -1
            mov r14, -1
            mov r15, -1
            push r15
            add s, 2
            pop r15
        End Asm
    Next
    Everything = s + i
End Function
Sub Main()
    Dim n As Long, rest As LongLong, q As LongLong, b As Byte, i As Integer, l As LongLong, a(0 To 1) As LongLong
    Dim Asm As Long         ' a name elsewhere
    Console.Show
    n = 5
    Check "Sum " & Sum(4, n) & " " & n, n = 6
    q = DivWide(1, 0, 10, rest)
    Check "2^64 \ 10 = " & q & " rest " & rest, q = 1844674407370955161 And rest = 6
    Check "loop " & Bytes("a banana and a kaya"), Bytes("a banana and a kaya") = 8
    Check "Double " & Twice(1.25), Twice(1.25) = 2.5
    Check "SaveAll " & Everything(), Everything() = 301
    Asm = 3
    b = 200: i = -5: l = 1
    n = 1: Asm
        movzx eax, b
        movsx ecx, i
        add eax, ecx
        add eax, ADDEND + KindA
        add eax, Asm
        mov n, eax
        lea rdx, l
        mov dword ptr [rdx + 4], 1
        mov rax, 10
        mov [Gl], rax
        mov Mine, 9
        inc Mine
    End Asm
    Check "sizes, constants " & n, n = 208
    Check "lea " & l, l = 4294967297
    Check "module variable " & Gl & " PerThread " & Mine, Gl = 10 And Mine = 10
    l = 5
    Asm
        xor eax, eax
        mov byte ptr [l + rax + 1], 1
        mov byte ptr [Gl + rax + 1], 1
        mov byte ptr Gl[rax + 2], 1
        #If Win64 Then
        mov ecx, 64
        #Else
        mov ecx, 1
        #End If
        mov n, ecx
    End Asm
    Check "index " & l & " " & Gl & " " & n, l = 261 And Gl = 65802
    Dbl = 1.5
    On Error Resume Next
    Asm
        movsd xmm0, Dbl
        mulsd xmm0, Dbl
        movsd Dbl, xmm0
        xor edx, edx
        mov eax, 0
        cpuid
    End Asm
    Check "Double in a module " & Dbl, Dbl = 2.25
    Console.WriteLine "failed: " & Fails
End Sub
