VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "HScrollBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's HScrollBar (vb6-lang/22-controls-b.md "HScrollBar, VScrollBar").
Option Explicit
Inherits ScrollBar

Friend Sub StartSize()
    StartAs 1275, 255
End Sub
