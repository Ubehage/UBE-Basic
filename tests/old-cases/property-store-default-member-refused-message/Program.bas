Attribute VB_Name = "Program"
' Set into a property with only a Property Get whose object's default member has no Property Set (Set H.K.RK = New
' Kid, Value with a Get and a Let; VB6, measured 2026-12-21: Invalid use of property). Before 0.0.290: "RK is a
' property without the procedure this store calls ... (VB6: Can't assign to read-only property)".
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  Set H.K.RK = New Kid
End Sub
