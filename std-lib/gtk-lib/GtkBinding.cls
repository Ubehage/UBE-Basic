VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkBinding"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The value of a control that GTK draws, which shows a field of a record.
Option Explicit
Inherits DataBinding

Friend Sub PutValue(ByVal Control As LongLong, ByVal NewValue As Variant)
    GtkAt(Control).BoundValue = NewValue
End Sub

Friend Function ValueNow(ByVal Control As LongLong) As Variant
    ValueNow = GtkAt(Control).BoundValue
End Function

Friend Function ControlNow(ByVal Control As LongLong) As Object
    Set ControlNow = GtkAt(Control)
End Function
