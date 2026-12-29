Attribute VB_Name = "Module2"
Option Explicit

Public H As Counter

Sub Remember2()
  Static R2 As Counter
  Set R2 = New Counter
  R2.Name = "module2 static"
  Set H = New Counter
  H.Name = "h"
End Sub
