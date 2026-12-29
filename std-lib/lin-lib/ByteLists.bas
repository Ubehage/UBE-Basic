Attribute VB_Name = "ByteLists"
' Bytes one after the other in memory that grows: for what is sent to the print server and written into a PDF file.
Option Explicit

Public Type ByteList
    At As LongLong
    Count As LongLong
    Room As LongLong
End Type

' There is place for More bytes.
Public Sub BytesRoom(B As ByteList, ByVal More As LongLong)
    Dim a As LongLong, n As LongLong
    If B.Count + More <= B.Room Then Exit Sub
    n = B.Room * 2
    If n < 256 Then n = 256
    If n < B.Count + More Then n = B.Count + More
    a = MemAlloc(n)
    If B.At <> 0 Then
        MemCopy a, B.At, B.Count
        MemFree B.At
    End If
    B.At = a: B.Room = n
End Sub

Public Sub BytesFree(B As ByteList)
    If B.At <> 0 Then MemFree B.At
    B.At = 0: B.Count = 0: B.Room = 0
End Sub

Public Sub BytesCopy(B As ByteList, ByVal Address As LongLong, ByVal N As LongLong)
    If N <= 0 Then Exit Sub
    BytesRoom B, N
    MemCopy B.At + B.Count, Address, N
    B.Count = B.Count + N
End Sub

Public Sub BytesOne(B As ByteList, ByVal Value As Long)
    BytesRoom B, 1
    MemByte(B.At + B.Count) = Value And 255
    B.Count = B.Count + 1
End Sub

' The highest byte first.
Public Sub BytesTwo(B As ByteList, ByVal Value As Long)
    BytesOne B, ShiftRight(Value And 65535, 8)
    BytesOne B, Value
End Sub

Public Sub BytesFour(B As ByteList, ByVal Value As Long)
    BytesTwo B, ShiftRight(Value And 4294967295^, 16)
    BytesTwo B, Value
End Sub

' Text of ASCII characters.
Public Sub BytesText(B As ByteList, ByVal Text As String)
    Dim i As LongLong, n As LongLong, p As LongLong
    n = Len(Text)
    If n = 0 Then Exit Sub
    p = StrPtr(Text)
    BytesRoom B, n
    For i = 0 To n - 1: MemByte(B.At + B.Count + i) = MemInteger(p + i * 2) And 255: Next
    B.Count = B.Count + n
End Sub

Public Sub BytesUtf8(B As ByteList, ByVal Text As String)
    Dim p As LongLong, n As LongLong
    p = Utf8Of(Text, n)
    BytesCopy B, p, n
    MemFree p
End Sub

' A number with up to three decimals and a blank after it, as PDF has them.
Public Sub BytesNumber(B As ByteList, ByVal Value As Double)
    Dim v As LongLong, d(0 To 23) As Byte, n As Long, part As Long, whole As LongLong
    v = Int(Abs(Value) * 1000 + 0.5)
    If Value < 0 And v > 0 Then BytesOne B, 45
    whole = v \ 1000: part = v - whole * 1000
    Do
        d(n) = 48 + whole Mod 10: whole = whole \ 10: n = n + 1
    Loop While whole > 0
    BytesRoom B, n + 5
    Do While n > 0
        n = n - 1
        BytesOne B, d(n)
    Loop
    If part > 0 Then
        BytesOne B, 46
        BytesOne B, 48 + part \ 100
        If part Mod 100 > 0 Then BytesOne B, 48 + (part \ 10) Mod 10
        If part Mod 10 > 0 Then BytesOne B, 48 + part Mod 10
    End If
    BytesOne B, 32
End Sub
