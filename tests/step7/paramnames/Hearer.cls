VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hearer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents Of1 As Holder
Public Heard As String

Private Sub Of1_Moved(Left As Single, ByVal Mid As String)
    Heard = Left & Mid & Left("xyz", 2) & Mid("abc", 2, 1)
    Left = Left + 1
End Sub
