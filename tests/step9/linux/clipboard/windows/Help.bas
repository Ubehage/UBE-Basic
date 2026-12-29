Attribute VB_Name = "Help"
Option Explicit
Public Function Sum(b() As Byte) As String
    Dim i As Long, k As Long
    For i = LBound(b) To UBound(b): k = (k * 31& + b(i)) And &HFFFFF: Next
    Sum = LBound(b) & ".." & UBound(b) & ":" & k
End Function
Public Function PicSum(ByVal p As StdPicture) As String
    Dim b() As Byte
    p.FileBytes b
    PicSum = p.Type & " " & p.Width & "x" & p.Height & " " & Sum(b)
End Function
Public Sub PutIn(ByVal d As LongLong, ByVal code As Long, ByVal h As LongLong)
    Dim f(0 To 3) As LongLong, m(0 To 2) As LongLong
    f(0) = code: f(2) = &HFFFFFFFF00000001^: f(3) = HolderOf(code)
    m(0) = f(3): m(1) = h
    If ComCall(d, 7, VarPtr(f(0)), VarPtr(m(0)), 1) <> 0 Then RaiseNumber 5
End Sub
