VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String
Public Other As Kid
Public Thing As Variant
Private mValue As Long
Private mWrite As Long

Public Property Get ReadOnly() As Long
  ReadOnly = 7
End Property

Public Property Let WriteOnly(ByVal NewValue As Long)
  mWrite = NewValue
  Console.WriteLine "  writeonly " & NewValue
End Property

Public Property Get Value() As Long
  Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
  mValue = NewValue
End Property

Public Sub Run()
  Console.WriteLine "  run " & Name
End Sub

Public Function Twice(ByVal N As Long) As Long
  Twice = (N * 2)
End Function

Public Function GiveVariant() As Variant
  Set GiveVariant = Me
End Function

Public Sub Add(ByVal N As Long, Optional ByVal M As Long = 100, Optional ByVal P As Long = 1000)
  Console.WriteLine "  add " & N & " " & M & " " & P
End Sub

Public Sub Many(ParamArray Items() As Variant)
  Console.WriteLine "  many " & (UBound(Items) + 1)
End Sub
