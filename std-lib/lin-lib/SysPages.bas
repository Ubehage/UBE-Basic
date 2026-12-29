Attribute VB_Name = "SysPages"
' The Linux side of the ANSI code pages (vb6-lang/00-foundations.md "The ANSI code page"): Windows' own conversions, from the
' tables of CodePages.bas. The code page of Linux itself is always 1252. win-lib has a module with the same procedures.
Option Explicit

' A code page made ready, by the first thread that needs it: the units of the 256 bytes; 1 for a byte that starts a pair; the
' unit for a pair without a character; the bytes of the 65536 units (0: none); the units of the pairs (0: none), first byte &H81
' to &HFE, second byte &H40 to &HFE.
Private Const P_LEAD As Long = 512
Private Const P_DEFAULT As Long = 768
Private Const P_BYTES As Long = 1024
Private Const P_PAIRS As Long = 132096
Private Const PAIR_ROW As Long = 191
Private Const PAIRS As Long = 24066
Private Pages(0 To 14) As LongLong

Private Function UnitAt(ByVal S As LongLong, ByVal K As LongLong) As Long
    UnitAt = MemInteger(S + K * 2) And &HFFFF&
End Function

Private Sub PutUnit(ByVal Address As LongLong, ByVal Unit As Long)
    If Unit > 32767 Then MemInteger(Address) = Unit - 65536 Else MemInteger(Address) = Unit
End Sub

' The bytes First (0: none) and Second for the character Unit.
Private Sub PutCode(ByVal T As LongLong, ByVal Unit As Long, ByVal Code As Long)
    PutUnit T + P_BYTES + Unit * 2, Code
End Sub

' Code page 1252. (A program that needs no other one does not hold their tables.)
Private Function WesternPage() As LongLong
    WesternPage = AtomicAdd(Pages(0), 0)
    If WesternPage = 0 Then WesternPage = Made(0, 1252, SINGLE_1252, "", EXTRA_1252)
End Function

Private Function PageBlock(ByVal Page As Long) As LongLong
    Dim k As Long
    Select Case Page
    Case 874: k = 1
    Case 932: k = 2
    Case 936: k = 3
    Case 949: k = 4
    Case 950: k = 5
    Case 1250 To 1258: k = Page - 1244
    End Select
    If k = 0 Or Page = 1252 Then PageBlock = WesternPage(): Exit Function
    PageBlock = AtomicAdd(Pages(k), 0)
    If PageBlock = 0 Then PageBlock = Made(k, Page, PageSingle(Page), PageDouble(Page), PageExtra(Page))
End Function

Private Function Made(ByVal Slot As Long, ByVal Page As Long, Singles As String, Doubles As String, Extras As String) As LongLong
    Dim t As LongLong, s As LongLong, k As Long, n As Long, u As Long, e As Long, c As Long, i As Long, other As LongLong
    n = P_PAIRS
    If Doubles <> "" Then n = n + PAIRS * 2
    t = MemAlloc(n)
    MemZero t, n
    s = StrPtr(Singles)
    For k = 0 To 127
        MemInteger(t + k * 2) = k
        PutCode t, k, k
    Next
    e = 63
    If Page = 932 Then e = &H30FB
    MemLong(t + P_DEFAULT) = e
    For k = 128 To 255
        u = UnitAt(s, k - 128)
        PutUnit t + k * 2, u
        If Doubles <> "" And k > 128 And k < 255 Then
            If Page <> 932 Or k < &HA0 Or (k > &HDF And k < &HFD) Then MemByte(t + P_LEAD + k) = 1
        End If
        If MemByte(t + P_LEAD + k) = 0 Then PutCode t, u, k
    Next
    ' the pairs; of two with the same character the first counts
    s = StrPtr(Doubles)
    n = StrLenB(s) \ 2
    k = 0
    Do While i < n
        u = UnitAt(s, i)
        i = i + 1
        If u = 35 Then
            k = k + UnitAt(s, i) - 256
            i = i + 1
        Else
            c = 1
            If u = 33 Then
                c = UnitAt(s, i) - 256
                u = UnitAt(s, i + 1)
                i = i + 2
            End If
            For c = c To 1 Step -1
                PutUnit t + P_PAIRS + k * 2, u
                If MemInteger(t + P_BYTES + u * 2) = 0 Then PutCode t, u, (k \ PAIR_ROW + &H81) * 256 + k Mod PAIR_ROW + &H40
                k = k + 1
                u = u + 1
            Next
        End If
    Loop
    s = StrPtr(Extras)
    n = StrLenB(s) \ 2
    For i = 0 To n - 1 Step 4
        u = UnitAt(s, i)
        c = (UnitAt(s, i + 2) - 256) * 256 + UnitAt(s, i + 3) - 256
        For k = 0 To UnitAt(s, i + 1) - 257
            PutCode t, u + k, c + k
        Next
    Next
    other = AtomicCompareExchange(Pages(Slot), t, 0)
    If other <> 0 Then
        MemFree t
        t = other
    End If
    Made = t
End Function

' The Units characters at S as bytes at Dest: "?" for one that the code page has not.
Private Function Encoded(ByVal T As LongLong, ByVal S As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, _
    ByVal Room As LongLong) As LongLong
    Dim i As LongLong, u As Long, c As Long, q As LongLong
    T = T + P_BYTES
    q = Dest
    For i = S To S + Units * 2 - 2 Step 2
        u = MemInteger(i) And &HFFFF&
        c = MemInteger(T + u * 2) And &HFFFF&
        If c = 0 And u <> 0 Then c = 63
        If Room = 0 Then
            If c > 255 Then q = q + 1
        ElseIf c > 255 Then
            MemByte(q) = c \ 256
            q = q + 1
            MemByte(q) = c And 255
        Else
            MemByte(q) = c
        End If
        q = q + 1
    Next
    Encoded = q - Dest
End Function

Private Function Decoded(ByVal T As LongLong, ByVal S As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    Dim i As LongLong, b As Long, c As Long, q As LongLong, u As Integer
    q = Dest
    Do While i < Bytes
        b = MemByte(S + i)
        i = i + 1
        u = MemInteger(T + b * 2)
        If b > 128 And i < Bytes Then
            If MemByte(T + P_LEAD + b) <> 0 Then
                c = MemByte(S + i)
                If c <> 0 Then i = i + 1
                u = 0
                If c >= &H40 And c < 255 Then u = MemInteger(T + P_PAIRS + ((b - &H81) * PAIR_ROW + c - &H40) * 2)
                If u = 0 Then u = MemLong(T + P_DEFAULT)
            End If
        End If
        MemInteger(q) = u
        q = q + 2
    Loop
    Decoded = (q - Dest) \ 2
End Function

' ---------------------------------------------------------------- any code page

' The code page of the user's language: 1252, the same on every Linux PC.
Public Function SysUserPage() As Long
    SysUserPage = 1252
End Function

' Writes the Units characters at Source as bytes at Dest and gives how many; with Room 0 only how many there would be.
Public Function SysPageEncode(ByVal Page As Long, ByVal Source As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, _
    ByVal Room As LongLong) As LongLong
    SysPageEncode = Encoded(PageBlock(Page), Source, Units, Dest, Room)
End Function

' The other way: the Bytes bytes at Source as characters at Dest, which has room for one from every byte. Gives how many.
Public Function SysPageDecode(ByVal Page As Long, ByVal Source As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    SysPageDecode = Decoded(PageBlock(Page), Source, Bytes, Dest)
End Function

' The same with the code page of the user's language.
Public Function SysUserEncode(ByVal Source As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, ByVal Room As LongLong) As LongLong
    SysUserEncode = Encoded(WesternPage(), Source, Units, Dest, Room)
End Function

Public Function SysUserDecode(ByVal Source As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    SysUserDecode = Decoded(WesternPage(), Source, Bytes, Dest)
End Function

' ---------------------------------------------------------------- the system's ANSI code page

' Fills 256 units at Table with the characters of the bytes; -1 for a byte that starts a character of two (none here).
Public Sub SysAnsiTable(ByVal Table As LongLong)
    MemCopy Table, WesternPage(), 512
End Sub

' The character of two bytes, or 0 when they are none.
Public Function SysAnsiPair(ByVal First As Long, ByVal Second As Long) As Long
End Function

Public Function SysAnsiEncode(ByVal Source As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, ByVal Room As LongLong) As LongLong
    SysAnsiEncode = Encoded(WesternPage(), Source, Units, Dest, Room)
End Function

Public Function SysAnsiDecode(ByVal Source As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    SysAnsiDecode = Decoded(WesternPage(), Source, Bytes, Dest)
End Function
