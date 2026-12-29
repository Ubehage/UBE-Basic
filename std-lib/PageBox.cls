VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PageBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a property page stands on: as VBControlExtender for a UserControl.
Option Explicit
Inherits VBControlExtender

Private mPage As UserControl

Friend Sub TakePage(ByVal Page As UserControl)
    Set mPage = Page
End Sub

Friend Function [@inner]() As UserControl
    Set [@inner] = mPage
    Set mPage = Nothing
End Function
