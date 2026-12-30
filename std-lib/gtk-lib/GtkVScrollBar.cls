VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkVScrollBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VScrollBar.
Option Explicit
Inherits GtkScrollBase

Friend Property Get IsUpright() As Boolean
    IsUpright = True
End Property
