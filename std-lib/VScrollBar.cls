VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "VScrollBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's VScrollBar (vb6-lang/22-controls-b.md "HScrollBar, VScrollBar").
Option Explicit
Inherits ScrollBar

Friend Property Get IsUpright() As Boolean
    IsUpright = True
End Property

Friend Sub StartSize()
    StartAs 255, 1275
End Sub
