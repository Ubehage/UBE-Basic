Attribute VB_Name = "Raw"
' A raw program (README.md): started by start16.s in 64-bit mode at &H100000, it writes to the memory of the text screen.
Option Explicit

Private Const VGA As Long = &HB8000
Private mRow As Long
Private mColumn As Long
Private mFailed As Long

' Drive and Sectors: what start16.s puts in rdi and rsi. The result goes back to it in eax.
Public Function Main(ByVal Drive As Long, ByVal Sectors As Long) As Long
    Dim k As Long
    For k = 0 To 80 * 25 - 1
        MemInteger(VGA + 2 * k) = &H1F20
    Next
    WriteText StrPtr("Main of a raw UBE program, first code of its file. Drive "), &H1F
    WriteNumber Drive, &H1E
    WriteText StrPtr(", sectors "), &H1F
    WriteNumber Sectors, &H1E
    NewLine
    NewLine
#If FAIL = 2 Then
    WriteText StrPtr("Now End ..."), &H1E
    End
#ElseIf FAIL Then
    WriteText StrPtr("Now an index outside its array ..."), &H1C
    Dim a(1 To 3) As Long
    a(Drive And 127) = 1            ' (the first disk is &H80)
    WriteText StrPtr("this must not be seen"), &H4F
#End If
    RunChecks
    NewLine
    NewLine
    WriteText StrPtr("Failed: "), &H1F
    WriteNumber mFailed, &H1E
    NewLine
    WriteText StrPtr("Type a key: "), &H1F
    k = WaitKey()
    WriteNumber k, &H1E
    NewLine
    Main = 1000 + mFailed
End Function

Public Sub Report(ByVal Number As Long, ByVal Good As Boolean)
    WriteNumber Number, &H1F
    If Good Then
        WriteText StrPtr(" ok  "), &H1A
    Else
        WriteText StrPtr(" WRONG  "), &H4F
        mFailed = mFailed + 1
    End If
    If mColumn > 68 Then NewLine
End Sub

' The key's scan code, from the keyboard's own ports.
Private Function WaitKey() As Long
    Dim b As Byte
    Do
        Asm
            in al, 64h
            mov b, al
        End Asm
    Loop While (b And 1) = 0
    Asm
        in al, 60h
        mov b, al
    End Asm
    WaitKey = b
End Function

Private Sub WriteText(ByVal Text As LongPtr, ByVal Colour As Long)
    Do While MemInteger(Text) <> 0
        PutChar MemInteger(Text), Colour
        Text = Text + 2
    Loop
End Sub

Private Sub WriteNumber(ByVal N As Long, ByVal Colour As Long)
    If N < 0 Then PutChar Asc("-"), Colour: N = -N
    If N > 9 Then WriteNumber N \ 10, Colour
    PutChar Asc("0") + N Mod 10, Colour
End Sub

Private Sub PutChar(ByVal Code As Long, ByVal Colour As Long)
    MemInteger(VGA + 160 * mRow + 2 * mColumn) = 256 * Colour + Code
    mColumn = mColumn + 1
    If mColumn = 80 Then NewLine
End Sub

Private Sub NewLine()
    mColumn = 0
    mRow = mRow + 1
End Sub
