Attribute VB_Name = "AddrTwo"
Option Explicit
' Step 4.10: AddressOf from a second module (AddrMain.bas).

#If Win32 Then
Private Declare Sub qsort Lib "msvcrt" (ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
#Else
Private Declare Sub qsort Lib "libc.so.6" (ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
#End If

Public Function CmpLongAddress() As LongPtr
    CmpLongAddress = AddressOf CmpLong
End Function

' a Private callback with the same name as no other: this module's own
Private Function CmpOwn(ByRef A As Integer, ByRef B As Integer) As Long
    CmpOwn = A - B
End Function

Public Function SortWithOwn() As String
    Dim v(2) As Integer
    v(0) = 3: v(1) = 1: v(2) = 2
    qsort VarPtr(v(0)), 3, 2, AddressOf CmpOwn
    SortWithOwn = v(0) & " " & v(1) & " " & v(2)
End Function
