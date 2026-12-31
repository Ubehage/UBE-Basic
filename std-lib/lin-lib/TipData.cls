VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TipData"
' The window that shows a tool tip.
Option Explicit

Public Tool As LongLong           ' the window that the text belongs to
Public Text As String
Public Wide As Long               ' longer lines are broken
Public Font As LongLong
Public State As Long              ' TIP_...
Public At As LongLong             ' where the mouse was when it came up or its time began anew: X, Y
