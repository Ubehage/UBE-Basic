Attribute VB_Name = "Mod2"
Option Explicit
Public GH As Holder
Public Type TR2
  H As Holder
End Type
Public GT(1) As TR2
Public Function MakeR2() As TR2
  Set MakeR2.H = New Holder
  Set MakeR2.H.K = New Kid
  MakeR2.H.K.M = 70
End Function
