VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hearer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' A class that hears the object, and writes on a form.
Public WithEvents O As UbeHear.Caller
Attribute O.VB_VarHelpID = -1
Public F As Listener
Public Heard As Long

Private Sub O_Asks(ByVal N As Long, Answer As Long)
    Answer = Told(N)
End Sub

Public Function Told(ByVal N As Long) As Long
    Heard = Heard + 1
    If Not F Is Nothing Then F.Label1.Caption = N
    Told = N
End Function
