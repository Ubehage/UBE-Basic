VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Job"
Attribute VB_Creatable = True
Attribute VB_Exposed = True
Option Explicit
Public Function Slow(ByVal Ms As Long) As Long
    Dim T As Double, X As Double
    T = Timer
    Do While (Timer - T) * 1000 < Ms: X = X + Sqr(X + 1): Loop
    Slow = App.ThreadID
End Function
Public Function Add(ByVal N As Long) As Long
    Total = Total + N: Add = Total
End Function
Public Sub ShowForm()
    FSrv.Show
End Sub
Public Sub HideForm()
    Unload FSrv
End Sub
