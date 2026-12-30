Attribute VB_Name = "BareMain"
Option Explicit
#If Linux = 0 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Flags As Long) As Long
#End If

' ActiveX controls without a window on UBE's forms (README.md). It moves the mouse and sends keys.
Public Sub Main()
    LogName = "Bare.txt"
    BareForm.Show
#If Linux = 0 Then
    SetWindowPos BareForm.hWnd, -1, 0, 0, 0, 0, 3            ' over all other windows, or the clicks would go to those
#End If
    BareForm.Steps
End Sub
