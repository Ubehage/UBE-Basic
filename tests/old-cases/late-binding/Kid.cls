VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String
Public Count As Long
Public Other As Kid
Public Thing As Variant
Private mValue As Long
Private mItems(1 To 3) As String

Public Sub Run()
  Console.WriteLine "  run " & Name
End Sub

Public Sub Add(ByVal N As Long, Optional ByVal M As Long = 100)
  Count = (Count + N + M)
End Sub

Public Function Twice(ByVal N As Long) As Long
  Twice = (N * 2)
End Function

Public Function Half(ByVal D As Double) As Double
  Half = (D / 2)
End Function

Public Function Greet(ByVal Who As String) As String
  Greet = "hi " & Who
End Function

Public Sub Bump(X As Long)
  X = (X + 1)
End Sub

Public Sub BumpVariant(X As Variant)
  X = (X + 1)
End Sub

Public Function Make(ByVal Name As String) As Kid
  Dim K As Kid
  Set K = New Kid
  K.Name = Name
  Set Make = K
End Function

Public Property Get Value() As Long
  Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
  mValue = NewValue
End Property

Public Property Get Item(ByVal Index As Long) As String
  Item = mItems(Index)
End Property

Public Property Let Item(ByVal Index As Long, ByVal NewValue As String)
  mItems(Index) = NewValue
End Property

Public Property Get Partner() As Kid
  Set Partner = Other
End Property

Public Property Set Partner(ByVal NewValue As Kid)
  Set Other = NewValue
End Property

Public Sub Fail()
  Err.Raise 5
End Sub

Private Sub Hidden()
End Sub

Private Sub Class_Terminate()
  Console.WriteLine "  end " & Name
End Sub
