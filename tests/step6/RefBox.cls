VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "RefBox"
Option Explicit
Implements RefMaker
Public Event Told(ByVal V As Variant, W As Variant, X() As Variant)
Public Last As Variant
Private mText As String

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Text = mText
End Property

Public Property Let Text(ByVal NewText As String)
    If NewText = "bad" Then Err.Raise 1234, "RefBox", "no good"
    mText = NewText
End Property

' Arguments, a ParamArray and an Optional before the value.
Public Property Let Item(ParamArray At() As Variant, ByVal V As Variant)
    mText = UBound(At) & ":" & V
    If UBound(At) >= 0 Then At(0) = "at"
End Property

Public Property Let Named(Optional ByVal At As Long = 7, ByVal V As Long)
    mText = At & "=" & V
End Property

Public Sub Double_(V As Variant)
    V = V + V
End Sub

Public Function Sum(ParamArray P() As Variant) As Double
    Dim x As Variant
    For Each x In P: Sum = Sum + x: Next
End Function

Private Function RefMaker_Fill(ParamArray P() As Variant) As Long
    Dim k As Long
    For k = 0 To UBound(P): P(k) = k + 1: Next
    RefMaker_Fill = UBound(P) + 1
End Function

Public Sub Tell(V As Variant)
    Dim x() As Variant, w As Long
    ReDim x(1): x(1) = "x"
    w = 5
    RaiseEvent Told(V, w, x)
    Last = w & x(1) & V
End Sub

Private Sub Class_Terminate()
    Gone = Gone + 1
End Sub
