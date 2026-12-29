VERSION 1.0 CLASS
Attribute VB_Name = "CnWork"
Option Explicit
Public Seen As Long
Public Function Add(ByVal A As Long, Optional ByVal B As Long = 10, Optional C As Variant) As Long
    If IsMissing(C) Then Add = A + B Else Add = A + B + C
End Function
Public Sub Put(S As String, X As Variant)
    S = S & "!"
    X = "changed"
    Seen = Len(S)
End Sub
Public Function Sum(ParamArray P() As Variant) As Double
    Dim i As Long
    For i = 0 To UBound(P): Sum = Sum + P(i): Next
End Function
Public Function Fail(ByVal N As Long) As Long
    Err.Raise N
End Function
Public Function Slow(ByVal N As Long) As String
    Dim i As Long, x As Double
    For i = 1 To N: x = x + Sqr(i): Next
    Slow = "done " & N
End Function
Private Sub Class_Terminate()
    Console.WriteLine "gone"
End Sub
