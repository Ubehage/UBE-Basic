Attribute VB_Name = "HuesMain"
' ide/Hues.bas against Windows' own functions for the same (shlwapi), for every 5th colour and every 4th hue.
Option Explicit
Private Declare Sub ColorRGBToHLS Lib "shlwapi" (ByVal Color As Long, ByRef Hue As Integer, ByRef Lum As Integer, ByRef Sat As Integer)
Private Declare Function ColorHLSToRGB Lib "shlwapi" (ByVal Hue As Integer, ByVal Lum As Integer, ByVal Sat As Integer) As Long

Public Sub Main()
    Dim r As Long, g As Long, b As Long, h As Long, s As Long, l As Long, h2 As Integer, s2 As Integer, l2 As Integer, good As Long, wrong As Long
    Console.Show
    For r = 0 To 255 Step 5: For g = 0 To 255 Step 5: For b = 0 To 255 Step 5
        HueOf RGB(r, g, b), h, s, l
        ColorRGBToHLS RGB(r, g, b), h2, l2, s2
        If s = s2 And l = l2 And (h = h2 Or s = 0) Then
            good = good + 1
        Else
            wrong = wrong + 1
            If wrong < 10 Then Console.WriteLine "WRONG " & r & "," & g & "," & b & ": " & h & " " & s & " " & l & " | expected " & h2 & " " & s2 & " " & l2
        End If
    Next: Next: Next
    For h = 0 To 240 Step 4: For s = 0 To 240 Step 4: For l = 0 To 240 Step 4
        ' (without saturation shlwapi gives black for every hue but 160; a gray is right)
        If ColorOf(h, s, l) = ColorHLSToRGB(IIf(s = 0, 160, h), l, s) Then
            good = good + 1
        Else
            wrong = wrong + 1
            If wrong < 20 Then Console.WriteLine "WRONG " & h & " " & s & " " & l & ": " & Hex$(ColorOf(h, s, l)) & " | expected " & Hex$(ColorHLSToRGB(h, l, s))
        End If
    Next: Next: Next
    Console.WriteLine good & " good, " & wrong & " wrong"
End Sub
