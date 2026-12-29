VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
' A class with a Private String * n field and a Static String * n local (one per object).

Private Const W As Long = 5
Private mName As String * W

Public Property Let Name(ByVal Value As String)
    mName = Value
End Property

Public Property Get Name() As String
    Name = mName
End Property

Public Function Count() As String
    Static c As String * 3
    If Left$(c, 1) = ChrW(0) Then c = ""
    c = RTrim$(c) & "+"
    Count = c
End Function
