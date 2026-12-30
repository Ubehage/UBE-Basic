Attribute VB_Name = "Changes"
' Code that is changed while the program runs: changes.txt replaces lines of it.
Option Explicit

#If Linux Then
Private Declare Sub qsort Lib "libc.so.6" (A As Any, ByVal N As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
#Else
Private Declare Sub qsort Lib "msvcrt" (A As Any, ByVal N As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
#End If
Private Enum Way
    Upwards = 1
    Downwards = -1
End Enum
Public Total As Long
Private mText As String
Private mList(1 To 3) As Long

Sub Main()
    Dim i As Long, order As LongPtr, a As ChangeMe, o As Object, w(0 To 2) As Long
    Set a = New ChangeMe
    Set o = a
    order = Address(AddressOf Compare)
    mText = "kept"
    For i = 1 To 20
        w(0) = 5: w(1) = 9: w(2) = 7
        Stop
        qsort w(0), 3, 4, order
        Debug.Print "round"; i; Number(i); w(0); w(1); w(2); a.Worth(i); o.Worth(i); a.Size; " "; Longer(i); Total; mList(2)
    Next
End Sub

Private Function Address(ByVal P As LongPtr) As LongPtr
    Address = P
End Function

' (called by the C library, which has its address from the start)
Private Function Compare(A As Long, B As Long) As Long
    Compare = Sgn(A - B) * Upwards
End Function

Function Number(ByVal N As Long) As Long
    Static calls As Long
    calls = calls + 1
    Total = Total + N
    mList(2) = mList(2) + 1
    Number = N + calls
End Function

Private Function Longer(ByVal N As Long) As String
    Dim big(1 To 3000) As Long
    big(N) = N
    Longer = "a"
    Longer = Longer & big(N) & mText
End Function

Private Function Unused(ByVal N As Long) As Long
    Unused = Number(N) + 1
End Function
