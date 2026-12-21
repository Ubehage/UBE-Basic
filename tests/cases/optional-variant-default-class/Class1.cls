VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
' A class whose methods have Optional Variant parameters, called from Program.bas.
Option Explicit
Private Const CLASS_DEFAULT As Long = 12

Public Function Show(Optional V As Variant = "cls", Optional W As Variant) As String
  Show = "Show: " & Describe(V) & " / " & Describe(W)
End Function

Public Sub Run(Optional N As Variant = 3, Optional M As Variant = CLASS_DEFAULT, Optional K As Variant = SHARED_DEFAULT)
  Console.WriteLine "Run: " & Describe(N) & " / " & Describe(M) & " / " & Describe(K)
End Sub

Public Property Get Item(Optional Key As Variant = #12/31/1999#) As String
  Item = "Item: " & Describe(Key)
End Property

Public Function Inside() As String
  Inside = "Inside: " & Show()
End Function
