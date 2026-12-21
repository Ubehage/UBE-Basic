Attribute VB_Name = "Program"
' A value stored into a property with only a Property Set and a Get that gives an object whose class has a default
' member (H.K.OK(1) = 5, Value marked Attribute Value.VB_UserMemId = 0): VB6 stores it into that default member
' (measured 2026-12-21). Default members are not built yet. Before 0.0.290: "H.K is no object, so no name can follow it after a dot".
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  Set H.K.KK = New Kid
  H.K.OK(1) = 5
End Sub
