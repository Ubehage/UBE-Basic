Attribute VB_Name = "Helps"
' F1 and What's This help (vb6-lang/20-forms.md "WhatsThisButton, WhatsThisHelp, WhatsThisMode, HelpContextID"). OtherWindows.ShowHelp opens the file.
Option Explicit

' WM_HELP came to V; Info is its HELPINFO: kind at 4 (2: a menu's item), number of the item at 8, the mouse at 32. The event Help goes from what
' has the focus (or was clicked with the "?" pointer) to what it stands on, up to the form; the first HelpContextID on that way that is not 0 is
' the topic. True: it is dealt with.
Public Function HelpAsked(ByVal V As Visual, ByVal Info As LongLong) As Boolean
    Dim f As Form, o As Visual, m As Menu, b As MenuBar, p(0 To 1) As Long, topic As Long, pops As Boolean, clicked As Boolean
    HelpAsked = True
    Set f = V.FormOf()
    If f Is Nothing Then Exit Function
    Set o = V
    If MemLong(Info + 4) = 2 Then
        If PopupForm <> 0 Then Set b = FormObject(PopupForm).Menus Else Set b = f.BarShown()
        If Not b Is Nothing Then Set m = b.ItemNumbered(MemLong(Info + 8))
        If Not m Is Nothing Then topic = m.HelpTopic
    ElseIf Win32.GetKeyState(112) >= 0 Then
        clicked = True
        p(0) = MemLong(Info + 32): p(1) = MemLong(Info + 36)
        Win32.ScreenToClient V.Ground, VarPtr(p(0))
        If Not V.BoxUnder(p(0), p(1)) Is Nothing Then Set o = V.BoxUnder(p(0), p(1))
    End If
    pops = clicked Or (f.RealForm.WhatsThisHelp And topic = 0)
    If pops Then topic = o.AskedTopic
    Do Until o Is Nothing
        If [@Handled]("Visual", "Help") Then
            If o.RaiseHelp() Or f.Handle = 0 Then Exit Function
        End If
        If topic = 0 And Not pops Then topic = o.HelpTopic
        Set o = o.StandsOn()
    Loop
    If topic <> 0 Then OtherWindows.ShowHelp f.RealForm.Handle, App.HelpFile, topic, pops
End Function
