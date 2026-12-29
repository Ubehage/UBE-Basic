Attribute VB_Name = "SysDeclare"
' The Linux side of Declares' arguments (std-lib's Declares): text as UTF-8 ending with a zero byte, in memory that stays the
' caller's. win-lib has a module with the same procedures. Linux has no arrays that both sides know, so the compiler refuses them.
Option Explicit

Private Declare Function strlen Lib "libc.so.6" (ByVal S As LongPtr) As LongPtr

' ---------------------------------------------------------------- text

' Writes the Units characters at Source as UTF-8 at Dest and gives how many bytes; with Room 0 only how many there would be. A byte
' that was no UTF-8 (SysNarrowDecode made it &HDC80 to &HDCFF) becomes that byte again; another surrogate without its partner U+FFFD.
Public Function SysNarrowEncode(ByVal Source As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, ByVal Room As LongLong) As LongLong
    Dim i As LongLong, n As LongLong, cp As Long, u2 As Long, size As Long
    Do While i < Units
        cp = MemInteger(Source + i * 2) And &HFFFF&
        i = i + 1
        If cp < 128 Then
            size = 1
        ElseIf cp < 2048 Then
            size = 2
        ElseIf cp < &HD800& Or cp > &HDFFF& Then
            size = 3
        ElseIf cp >= &HDC80& And cp <= &HDCFF& Then
            size = 1
            cp = cp - &HDC00&
        Else
            size = 3
            If cp < &HDC00& And i < Units Then
                u2 = MemInteger(Source + i * 2) And &HFFFF&
                If u2 >= &HDC00& And u2 <= &HDFFF& Then
                    cp = 65536 + (cp - &HD800&) * 1024 + (u2 - &HDC00&)
                    i = i + 1
                    size = 4
                End If
            End If
            If size = 3 Then cp = &HFFFD&
        End If
        If Room > 0 Then
            Select Case size
            Case 1
                MemByte(Dest + n) = cp
            Case 2
                MemByte(Dest + n) = 192 Or (cp \ 64)
                MemByte(Dest + n + 1) = 128 Or (cp And 63)
            Case 3
                MemByte(Dest + n) = 224 Or (cp \ 4096)
                MemByte(Dest + n + 1) = 128 Or ((cp \ 64) And 63)
                MemByte(Dest + n + 2) = 128 Or (cp And 63)
            Case Else
                MemByte(Dest + n) = 240 Or (cp \ 262144)
                MemByte(Dest + n + 1) = 128 Or ((cp \ 4096) And 63)
                MemByte(Dest + n + 2) = 128 Or ((cp \ 64) And 63)
                MemByte(Dest + n + 3) = 128 Or (cp And 63)
            End Select
        End If
        n = n + size
    Loop
    SysNarrowEncode = n
End Function

' The other way: the Bytes bytes at Source as characters at Dest, which has room for one from every byte. Gives how many. A byte that
' is no UTF-8 becomes &HDC00 and the byte, so it comes back unchanged.
Public Function SysNarrowDecode(ByVal Source As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    Dim i As LongLong, o As LongLong, b As Long, cp As Long, need As Long, j As Long, c As Long, good As Boolean
    Do While i < Bytes
        b = MemByte(Source + i)
        need = 0
        cp = b
        If b >= 194 And b <= 223 Then
            need = 1: cp = b And 31
        ElseIf b >= 224 And b <= 239 Then
            need = 2: cp = b And 15
        ElseIf b >= 240 And b <= 244 Then
            need = 3: cp = b And 7
        End If
        good = (b < 128 Or need > 0) And i + need < Bytes
        For j = 1 To need
            If Not good Then Exit For
            c = MemByte(Source + i + j)
            If c < 128 Or c > 191 Then good = False
            cp = cp * 64 + (c And 63)
        Next
        If need = 2 And (cp < 2048 Or (cp >= &HD800& And cp <= &HDFFF&)) Then good = False
        If need = 3 And (cp < 65536 Or cp > &H10FFFF) Then good = False
        If Not good Then cp = &HDC00& + b: need = 0
        i = i + 1 + need
        If cp >= 65536 Then
            cp = cp - 65536
            MemInteger(Dest + o * 2) = &HD800& + cp \ 1024 - 65536
            MemInteger(Dest + o * 2 + 2) = &HDC00& + (cp And 1023) - 65536
            o = o + 2
        Else
            If cp > 32767 Then MemInteger(Dest + o * 2) = cp - 65536 Else MemInteger(Dest + o * 2) = cp
            o = o + 1
        End If
    Loop
    SysNarrowDecode = o
End Function

' Memory for a text of Bytes bytes and two zero bytes, with its length in the 8 bytes before (0: none left).
Public Function SysTextNew(ByVal Bytes As LongLong) As LongLong
    Dim p As LongLong
    p = SysAlloc(Bytes + 10)
    If p = 0 Then Exit Function
    MemLongLong(p) = Bytes
    SysTextNew = p + 8
End Function

' How long the text at Text is: the one given to the callee (First) keeps its length, another ends at its zero byte.
Public Function SysTextBytes(ByVal Text As LongLong, ByVal First As LongLong, ByVal Wide As Long) As LongLong
    If Text = 0 Then Exit Function
    If Text = First Then
        SysTextBytes = MemLongLong(Text - 8)
    ElseIf Wide <> 0 Then
        Do While MemInteger(Text + SysTextBytes) <> 0
            SysTextBytes = SysTextBytes + 2
        Loop
    Else
        SysTextBytes = strlen(Text)
    End If
End Function

' The text given is freed; one the callee put there is the callee's.
Public Sub SysTextFree(ByVal Text As LongLong, ByVal First As LongLong)
    If First <> 0 Then SysFree First - 8
End Sub

' 1: texts are remembered as they were before the call.
Public Function SysTextTwice() As LongLong
    SysTextTwice = 1
End Function

' The text a Declare gave stays the library's (as C functions that give a text do).
Public Sub SysResultFree(ByVal Text As LongLong)
End Sub

' ---------------------------------------------------------------- whole arrays: Windows only

Public Function SysSafeNew(ByVal Word As LongLong, ByVal Dims As LongLong, ByVal ElemSize As LongLong) As LongLong
End Function

Public Sub SysSafeSetBound(ByVal Array1 As LongLong, ByVal Dimension As LongLong, ByVal Count As LongLong, ByVal Lower As LongLong)
End Sub

Public Sub SysSafeBound(ByVal Array1 As LongLong, ByVal Dimension As LongLong, ByRef Count As LongLong, ByRef Lower As LongLong)
End Sub

Public Function SysSafeFill(ByVal Array1 As LongLong, ByVal FixedSize As Boolean) As Boolean
End Function

Public Function SysSafeDims(ByVal Array1 As LongLong) As LongLong
End Function

Public Function SysSafeSize(ByVal Array1 As LongLong) As LongLong
End Function

Public Function SysSafeData(ByVal Array1 As LongLong) As LongLong
End Function

Public Function SysSafeTotal(ByVal Array1 As LongLong) As LongLong
End Function

Public Sub SysSafeFree(ByVal Array1 As LongLong)
End Sub
