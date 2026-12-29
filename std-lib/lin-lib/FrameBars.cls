VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FrameBars"
' The scroll bars at the edges of a window.
Option Explicit

Public Across As ScrollData       ' SB_HORZ
Public Down As ScrollData         ' SB_VERT
Public Held As ScrollData         ' the one that the mouse holds
