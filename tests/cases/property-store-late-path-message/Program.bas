Attribute VB_Name = "Program"
' A store with arguments into a member of an object reached late through an object in the middle of the names
' (O.K.W("x") = 2, O As Object) is not built yet; 0.0.289 before its review said "W is a Function".
Option Explicit
Sub Main()
  Dim H As New Holder
  Dim O As Object
  Set H.K = New Kid
  Set O = H
  O.K.W("x") = 2
End Sub
