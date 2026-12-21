VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
' A class that holds a Kid and has a property W of its own, which a store through Holder.K.W must not reach.
Option Explicit
Public M As Long
Public K As Kid

Property Let W(Optional J As String = "a", ByVal NewV As Long)
  M = (NewV + 1000)
End Property
