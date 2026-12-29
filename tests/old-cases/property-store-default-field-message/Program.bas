Attribute VB_Name = "Program"
' A class whose default member is a field (Attribute M.VB_VarUserMemId = 0 after Public M As Long, as VB6 writes it);
' a value stored into a property with only a Get that gives such an object (H.K.RK = 7) goes to M in VB6 (measured
' 2026-12-21). Default members are not built yet. Before: the attribute line was refused (= was expected here).
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  Set H.K.KK = New Kid
  H.K.RK = 7
End Sub
