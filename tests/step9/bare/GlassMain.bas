Attribute VB_Name = "GlassMain"
Option Explicit
#If Linux = 0 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Flags As Long) As Long
#End If

' A control with BackStyle 0 and a window on UBE's form (README.md). It moves the mouse and sends keys.
Public Sub Main()
    LogName = "Glassy.txt"
    GlassForm.Show
#If Linux = 0 Then
    SetWindowPos GlassForm.hWnd, -1, 0, 0, 0, 0, 3            ' over all other windows, or the clicks would go to those
#End If
    GlassForm.Steps
End Sub
