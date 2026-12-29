Attribute VB_Name = "Program"
' A value stored into a property with only a Property Set and a Get that gives an object, through a path
' (H.K.OK(1) = New Kid). VB6 stores it into the default member of the object the Get gives, and Kid has none (error
' 438 when it runs, 91 for Nothing; measured 2026-12-21).
Option Explicit
Sub Main()
  Dim H As New Holder
  H.K.OK(1) = New Kid
End Sub
