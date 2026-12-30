Attribute VB_Name = "SysPages"
' The Windows side of the ANSI code pages (vb6-lang/00-foundations.md "The ANSI code page"). lin-lib has a module with the same
' procedures.
Option Explicit

Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, _
    ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function IsDBCSLeadByteEx Lib "kernel32" (ByVal CodePage As Long, ByVal TestChar As Byte) As Long
Private Declare Function GetACP Lib "kernel32" () As Long
Private Declare Function GetLocaleInfoEx Lib "kernel32" (ByVal lpLocaleName As LongPtr, ByVal LCType As Long, _
    ByVal lpLCData As LongPtr, ByVal cchData As Long) As Long

Private Const ONE_CALL As LongLong = 1073741824    ' the most bytes given to Windows at once

' ---------------------------------------------------------------- any code page

' The code page of the user's language (LOCALE_IDEFAULTANSICODEPAGE as a number); of one that has none, the system's.
Public Function SysUserPage() As Long
    Dim n As Long
    If GetLocaleInfoEx(0, &H20001004, VarPtr(n), 2) <> 0 Then SysUserPage = n
End Function

' Writes the Units characters at Source as bytes at Dest and gives how many; with Room 0 only how many there would be.
Public Function SysPageEncode(ByVal Page As Long, ByVal Source As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, _
    ByVal Room As LongLong) As LongLong
    Dim k As Long, n As Long, at As LongLong
    Do While at < Units
        ' (pieces that Windows can count; a pair of surrogates stays whole)
        If Units - at > 268435456 Then k = 268435456 Else k = Units - at
        If at + k < Units Then
            If (MemInteger(Source + (at + k - 1) * 2) And &HFC00&) = &HD800& Then k = k - 1
        End If
        If Room > 0 Then
            If Room - SysPageEncode > ONE_CALL Then n = ONE_CALL Else n = Room - SysPageEncode
            n = WideCharToMultiByte(Page, 0, Source + at * 2, k, Dest + SysPageEncode, n, 0, 0)
        Else
            n = WideCharToMultiByte(Page, 0, Source + at * 2, k, 0, 0, 0, 0)
        End If
        SysPageEncode = SysPageEncode + n
        at = at + k
    Loop
End Function

' The other way: the Bytes bytes at Source as characters at Dest, which has room for one from every byte. Gives how many.
Public Function SysPageDecode(ByVal Page As Long, ByVal Source As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    Dim k As Long
    If Bytes <= 0 Then Exit Function
    If Bytes <= 2147483647 Then
        k = Bytes
        SysPageDecode = MultiByteToWideChar(Page, 0, Source, k, Dest, k)
        Exit Function
    End If
    ' (in two pieces; a character of two bytes on the border would be cut, so the border is an ASCII character)
    k = ONE_CALL
    Do While k > 1 And MemByte(Source + k - 1) >= 128
        k = k - 1
    Loop
    SysPageDecode = MultiByteToWideChar(Page, 0, Source, k, Dest, k)
    SysPageDecode = SysPageDecode + SysPageDecode(Page, Source + k, Bytes - k, Dest + SysPageDecode * 2)
End Function

' The same with the code page of the user's language.
Public Function SysUserEncode(ByVal Source As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, ByVal Room As LongLong) As LongLong
    SysUserEncode = SysPageEncode(SysUserPage(), Source, Units, Dest, Room)
End Function

Public Function SysUserDecode(ByVal Source As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    SysUserDecode = SysPageDecode(SysUserPage(), Source, Bytes, Dest)
End Function

' ---------------------------------------------------------------- the ANSI code page of what is in files

' The system's. When that is UTF-8 (a manifest with ActiveCodePage=UTF-8, or the user's setting) the one of the user's language: files made before
' stay readable, and texts in records keep their length in bytes.
Private Function FilePage() As Long
    FilePage = GetACP()
    If FilePage <> 65001 Then Exit Function
    FilePage = SysUserPage()
    If FilePage = 0 Or FilePage = 65001 Then FilePage = 1252
End Function

' Fills 256 units at Table with the characters of the bytes; -1 for a byte that starts a character of two.
Public Sub SysAnsiTable(ByVal Table As LongLong)
    Dim k As Long, b As Byte, page As Long
    page = FilePage()
    For k = 0 To 255
        b = k
        If IsDBCSLeadByteEx(page, b) <> 0 Then
            MemInteger(Table + k * 2) = -1
        ElseIf MultiByteToWideChar(page, 0, VarPtr(b), 1, Table + k * 2, 1) = 0 Then
            MemInteger(Table + k * 2) = 63
        End If
    Next
End Sub

' The character of two bytes, or 0 when they are none.
Public Function SysAnsiPair(ByVal First As Long, ByVal Second As Long) As Long
    Dim b(0 To 1) As Byte, u As Integer
    b(0) = First
    b(1) = Second
    If MultiByteToWideChar(FilePage(), 8, VarPtr(b(0)), 2, VarPtr(u), 1) = 1 Then SysAnsiPair = u And &HFFFF&
End Function

Public Function SysAnsiEncode(ByVal Source As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, ByVal Room As LongLong) As LongLong
    SysAnsiEncode = SysPageEncode(FilePage(), Source, Units, Dest, Room)
End Function

Public Function SysAnsiDecode(ByVal Source As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    SysAnsiDecode = SysPageDecode(FilePage(), Source, Bytes, Dest)
End Function
