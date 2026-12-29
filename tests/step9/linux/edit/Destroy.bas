Attribute VB_Name = "Destroy"
Option Explicit
' Destroy: what a program may do to a text box in its events (destroy it, change it), and odd numbers in messages. It must only come to its end.
Private Declare Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, _
    ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, _
    ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private mHost As LongLong, mBox As LongLong, mWhat As Long, mCode As Long, mDone As Long

Private Function Host(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim s As String
    If Msg = 273 And mWhat > 0 And mBox <> 0 Then
        If (W \ 65536 And 65535) = mCode Then
            mDone = mDone + 1
            Select Case mWhat
            Case 1: DestroyWindow mBox
            Case 2: mWhat = 0: s = "x": ProbeW.SendMessageW mBox, 12, 0, StrPtr(s): mWhat = 2
            Case 3: mWhat = 0: s = "": ProbeW.SendMessageW mBox, 177, 0, -1: ProbeW.SendMessageW mBox, 194, 1, StrPtr(s & ""): mWhat = 3
            Case 4: mWhat = 0: ProbeW.SendMessageW mBox, 199, 0, 0: mWhat = 4
            End Select
        End If
    End If
    Host = DefWindowProcW(hWnd, Msg, W, L)
End Function

Private Sub Make(ByVal Style As Long)
    Dim s As String
    If IsWindow(mBox) <> 0 Then DestroyWindow mBox
    s = "some words here" & vbCrLf & "and more of them, longer than the box" & vbCrLf & vbCrLf & "end"
    mBox = 0
    mBox = CreateWindowExW(0, StrPtr("UBE.Edit"), StrPtr(s), Style Or &H50000000, 5, 5, 120, 60, mHost, 77, 0, 0)
    ProbeW.SetFocus mBox
End Sub

Sub Main()
    Dim k As Variant, c As Variant, st As Variant, i As Long, m As Long, a As LongLong, b As LongLong, n(0 To 3) As Variant
    PlayStart
    Register "D.Host", AddressOf Host
    mHost = CreateWindowExW(0, StrPtr("D.Host"), 0, &H90000000, 0, 0, 400, 300, 0, 0, 0, 0)
    For Each st In Array(&H80, &H44, &H3000C4, &H81, &HA0)
        For Each c In Array(&H100, &H200, &H300, &H400, &H501, &H601, &H602)
            For Each k In Array(1, 2, 3, 4)
                For i = 0 To 13
                    mWhat = 0
                    Make st
                    ProbeW.SendMessageW mBox, 197, IIf(c = &H501, 5, 0), 0
                    ProbeW.SendMessageW mBox, 177, 3, 40
                    mWhat = k: mCode = c
                    Act i
                Next
            Next
        Next
    Next
    mWhat = 0
    Console.WriteLine mDone & " events answered with a change or the end of the box"
    For Each st In Array(&H80, &H44, &H3000C4, &H81, &HA0)
        Make st
        Rnd -1: Randomize 5
        For i = 1 To 40000
            m = 176 + Int(Rnd * 40)
            a = Odd(): b = Odd()
            Select Case m
            Case 176, 179, 180, 194, 196, 203, 178: b = 0: If m = 176 Then a = 0           ' (addresses)
            End Select
            If m = 203 Then a = 0
            If m <> 178 And m <> 196 Then ProbeW.SendMessageW mBox, m, a, b
            If i Mod 7 = 0 Then ProbeW.SendMessageW mBox, Array(513, 512, 514, 515, 276, 277, 522, 526, 256, 275)(Int(Rnd * 10)), Safe(a), b
            If i Mod 50 = 0 Then UpdateWindow mBox
            If i Mod 500 = 0 Then Make st
        Next
        Console.WriteLine "style " & Hex$(st) & ": 40000 odd messages"
    Next
End Sub

Private Function Odd() As LongLong
    Odd = Array(0, -1, 1, 5, 40, 65535, 65536, 2147483647, -2147483647, &H7FFFFFFFFFFFFFFF^, 4294967295^, 131077, -65536)(Int(Rnd * 13))
End Function

' No key that uses the clipboard (the pretended one is on anyway).
Private Function Safe(ByVal N As LongLong) As LongLong
    Safe = N
    If N = 45 Or N = 46 Then Safe = 0
End Function

Private Sub Act(ByVal I As Long)
    Dim s As String
    s = "text" & vbCrLf & "of a program"
    Select Case I
    Case 0: ProbeW.SendMessageW mBox, 258, 97, 1
    Case 1: ProbeW.SendMessageW mBox, 258, 8, 1
    Case 2: ProbeW.SendMessageW mBox, 256, 46, 1
    Case 3: ProbeW.SendMessageW mBox, 194, 1, StrPtr(s)
    Case 4: ProbeW.SendMessageW mBox, 199, 0, 0
    Case 5: ProbeW.SendMessageW mBox, 258, 97, 1: ProbeW.SendMessageW mBox, 199, 0, 0
    Case 6: ProbeW.SendMessageW mBox, 12, 0, StrPtr(s)
    Case 7: ProbeW.SendMessageW mBox, 256, 34, 1: ProbeW.SendMessageW mBox, 256, 35, 1: ProbeW.SendMessageW mBox, 256, 33, 1
    Case 8: ProbeW.SendMessageW mBox, 513, 1, 30 * 65536 + 100: ProbeW.SendMessageW mBox, 512, 1, 90 * 65536 + 150: ProbeW.SendMessageW mBox, 514, 0, 0
    Case 9: ProbeW.SendMessageW mBox, 515, 1, 30 * 65536 + 60
    Case 10: ProbeW.SetFocus mHost: ProbeW.SetFocus mBox
    Case 11: ProbeW.SendMessageW mBox, 277, 1, 0: ProbeW.SendMessageW mBox, 276, 1, 0: ProbeW.SendMessageW mBox, 522, -7864320, 0
    Case 12: ProbeW.SendMessageW mBox, 48, 0, 1: ProbeW.SetWindowPos mBox, 0, 0, 0, 50, 20, 22
    Case 13: ProbeW.SendMessageW mBox, 768, 0, 0: ProbeW.SendMessageW mBox, 770, 0, 0
    End Select
    If IsWindow(mBox) <> 0 Then UpdateWindow mBox
End Sub
