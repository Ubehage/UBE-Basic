Attribute VB_Name = "Notes"
Option Explicit
' What happened to the controls, in order.
Public Lines As String

Public Sub Note(ByVal Text As String)
    Lines = Lines & Text & " "
End Sub
