VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Watcher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents Box As TextBox
Public WithEvents Button As CommandButton
Public WithEvents Win As Form

Private Sub Box_Change()
    Ev "Watcher: " & Box.Text
End Sub

Private Sub Button_Click()
    Ev "Watcher: Click"
End Sub

Private Sub Win_Unload(Cancel As Integer)
    Ev "Watcher: Unload " & Win.Caption
End Sub
