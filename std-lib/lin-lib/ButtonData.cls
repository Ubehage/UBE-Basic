VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ButtonData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a window of the class BUTTON keeps (Buttons.bas).
Option Explicit

Public Font As LongLong
Public Image As LongLong          ' BM_SETIMAGE
Public State As Long              ' the BST_ bits of BM_GETSTATE and those of Buttons.bas
