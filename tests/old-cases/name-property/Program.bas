' Property is a name as in VB6 (0.0.178): a module's and a local variable, a record's member, a parameter,
' a record variable (Property.Property = 9) and a Sub called with Call, beside a Property Get.
Option Explicit

Private Type Holder
  Property As Long
End Type

Dim Property As Long

Sub Main()
  Dim R As Holder

  Console.Show
  Property = 5
  Console.WriteLine "1 " & Property & " " & Value
  R.Property = 6
  Console.WriteLine "2 " & R.Property
  Locals
  Call Setting(7)
  Records
End Sub

Sub Locals()
  Dim Property As String
  Property = "x"
  Console.WriteLine "3 " & Property
End Sub

Sub Records()
  Dim Property As Holder
  Property.Property = 9
  Console.WriteLine "5 " & Property.Property
End Sub

Sub Setting(ByVal Property As Long)
  Console.WriteLine "4 " & Property
End Sub

Property Get Value() As Long
  Value = 8
End Property
