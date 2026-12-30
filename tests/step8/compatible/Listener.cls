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

Private WithEvents mItem As Item
Public Heard As String

Public Sub Hear(ByVal It As Item)
    Set mItem = It
End Sub

Private Sub mItem_Changed(ByVal Size As Long)
    Heard = Heard & " " & Size
End Sub
