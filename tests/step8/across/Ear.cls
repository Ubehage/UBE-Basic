VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Ear"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents Source As UbeShare.Tally
Attribute Source.VB_VarHelpID = -1
Public Heard As Long

Private Sub Source_Told(ByVal N As Long)
    AtomicAdd Heard, N
End Sub
