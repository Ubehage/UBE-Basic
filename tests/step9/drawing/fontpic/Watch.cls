VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Watch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents Font As StdFont
Attribute Font.VB_VarHelpID = -1

Private Sub Font_FontChanged(ByVal PropertyName As String)
    Say "FontChanged " & PropertyName
End Sub
