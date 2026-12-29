VERSION 1.0 CLASS
Attribute VB_Name = "Emitter"
Public Event Fired(ByVal S As String)
Public Sub Fire()
    RaiseEvent Fired("again" & 1)
End Sub
