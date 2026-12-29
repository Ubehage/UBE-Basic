VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Listener"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents Source As Gauge
Public Notes As String
Public Refuse As Boolean

Private Sub Source_Changed(ByVal OldValue As Long, ByVal NewValue As Long)
    Notes = Notes & "[changed " & OldValue & " " & NewValue & "]"
End Sub

Private Sub Source_Asking(ByVal Question As String, Cancel As Boolean)
    Notes = Notes & "[asking " & Question & "]"
    If Refuse Then Cancel = True
End Sub
