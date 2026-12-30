VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Listener"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents Source As UbeLanes.Lane
Attribute Source.VB_VarHelpID = -1
Public Heard As String

Private Sub Source_Tick(ByVal N As Long, ByVal Thread As Long)
    Heard = Heard & N & IIf(Thread = Source.Thread, " ", "? ")
End Sub
