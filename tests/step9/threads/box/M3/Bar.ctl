VERSION 5.00
Begin VB.UserControl Bar
   ClientWidth = 1500
   ClientHeight = 300
End
Attribute VB_Name = "Bar"
Option Explicit
Public Event Changed()
Public Sub Poke()
    RaiseEvent Changed
End Sub
