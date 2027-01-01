Attribute VB_Name = "MOpen"
Option Explicit
Private mCases() As String, mCount As Long, mNow As Long, mName As String, mSteps As String, mWait As Long
Private mEvents As String, mWide As Long, mHigh As Long, mPops As Long, mFile As Integer, mThreads As Boolean, mTries As Long

Public Sub Ev(ByVal What As String)
    If mEvents <> "" Then mEvents = mEvents & ", "
    mEvents = mEvents & What
End Sub

Private Sub Say(ByVal Text As String)
    Print #mFile, Text
End Sub

Private Sub One(ByVal Name As String, ByVal Steps As String)
    If mCount = 0 Then ReDim mCases(0 To 199)
    mCases(mCount) = Name & "|" & Steps
    mCount = mCount + 1
End Sub

' Steps: F Alt+F, P the popup menu, d u l r Down, Up, Left, Right, e Enter, x Esc, ? what is open now, w waits, mN/M the mouse to row N of M, c a click,
' !name a change (Change).
Private Sub Cases()
    One "text of the chosen item", "F d ? !text2 ? e"
    One "text of another item", "F d d ? !text2 ? e"
    One "text much longer", "F d ? !long2 ? e"
    One "text longer and back", "F d !long2 ? !text2 ? e"
    One "text of a menu under an item", "F ? !textsub ? d e"
    One "item added below", "F d ? !add ? e"
    One "item added below, then Down", "F d ? !add ? d ? e"
    One "item added above", "F u ? !add ? e"
    One "item added above, then Up", "F u ? !add ? u ? e"
    One "two items added above", "F u ? !add !add2 ? e"
    One "item removed below", "!add F d ? !drop ? e"
    One "item removed above", "!add F u ? !drop ? e"
    One "the chosen item removed", "!add F d d d d ? !drop ? e"
    One "the chosen item removed, then Down", "!add F d d d d ? !drop ? d ? e"
    One "item hidden below", "F d ? !hide3 ? e"
    One "item hidden above", "F u ? !hide3 ? e"
    One "the chosen item hidden", "F d d ? !hide3 ? d ? e"
    One "item hidden and shown", "F d ? !hide3 !show3 ? e"
    One "the chosen item hidden and shown", "F d d ? !hide3 !show3 ? e x"
    One "item shown above", "!hide3 F u ? !show3 ? e"
    One "the chosen item disabled", "F d ? !off2 ? e"
    One "the chosen item disabled and enabled", "F d ? !off2 !on2 ? e"
    One "another item disabled", "F d ? !off3 ? d ? e x"
    One "the chosen item checked", "F d ? !check2 ? e"
    One "another item checked", "F d ? !check3 ? e"
    One "submenu open: a text in the menu above", "F u u r ? !text2 ? e"
    One "submenu open: an item added to the menu above, before it", "F u u r ? !add ? e"
    One "submenu open: an item removed from the menu above", "!add F u u r ? !drop ? d ? e"
    One "submenu open: its text changed", "F u u r ? !textsub ? e"
    One "submenu open: an item added in it", "F u u r ? !sadd ? d d d ? e"
    One "submenu open: an item removed in it", "!sadd F u u r ? !sdrop ? e"
    One "submenu open: a text in it", "F u u r ? !stext1 ? e"
    One "submenu open: disabled", "F u u r ? !offsub ? e x x"
    One "submenu open: hidden", "F u u r ? !hidesub ? x ? d ? e x x"
    One "submenu open: then Left", "F u u r ? !add ? l ? e"
    One "the open title gets another text", "F d ? !title ? e"
    One "the next title gets another text", "F d ? !title2 ? r ? e x"
    One "a title comes", "F d ? !showpop ? e x"
    One "the next title goes", "F d ? !hideedit ? r ? e x x"
    One "the open title is disabled", "F d ? !offfile ? e x x"
    One "popup: text", "P d ? !ptext2 ? e"
    One "popup: item added", "P d ? !padd ? d ? e"
    One "popup: item added above", "!padd P u ? !padd2 ? e"
    One "popup: item removed above", "!padd P u ? !pdrop ? e x"
    One "popup: item hidden", "P d d ? !phide1 ? e"
    One "popup: the chosen item hidden", "P d ? !phide1 ? d e"
    One "popup: disabled", "P d ? !poff1 ? e x"
    One "mouse: item added, then a click on it", "P m3/3 ? !padd ? m4/4 ? c x"
    One "mouse: item removed above, click where it stands now", "P m3/3 ? !phide1 ? m2/2 ? c x"
    One "mouse: item added below, click where the mouse is", "P m2/3 ? !padd ? c x"
    One "many changes at once", "F d ? !many ? e"
End Sub

' The change Name, in the form's thread or in one of its own.
Private Sub Change(ByVal Name As String)
#If Win64 Or Linux Then
    If mThreads Then CallNew Change1(Name): Exit Sub
#End If
    Change1 Name
End Sub

Public Sub Change1(ByVal Name As String)
    Dim i As Long
    On Error GoTo Bad
    With FOpen
    Select Case Name
    Case "text2": .mnuTwo.Caption = "&Two 2"
    Case "long2": .mnuTwo.Caption = "&Two with a very much longer text than all the others"
    Case "textsub": .mnuSub.Caption = "&Sub with another text"
    Case "add": Load .mnuItem(1): .mnuItem(1).Caption = "Item 1"
    Case "add2": Load .mnuItem(2): .mnuItem(2).Caption = "Item 2"
    Case "drop": Unload .mnuItem(1)
    Case "hide3": .mnuThree.Visible = False
    Case "show3": .mnuThree.Visible = True
    Case "off2": .mnuTwo.Enabled = False
    Case "on2": .mnuTwo.Enabled = True
    Case "off3": .mnuThree.Enabled = False
    Case "check2": .mnuTwo.Checked = True
    Case "check3": .mnuThree.Checked = True
    Case "sadd": Load .mnuSItem(1): .mnuSItem(1).Caption = "S item 1"
    Case "sdrop": Unload .mnuSItem(1)
    Case "stext1": .mnuS1.Caption = "S one with another text"
    Case "offsub": .mnuSub.Enabled = False
    Case "hidesub": .mnuSub.Visible = False
    Case "title": .mnuFile.Caption = "&File with more text"
    Case "title2": .mnuEdit.Caption = "&Edit with more text"
    Case "showpop": .mnuPop.Visible = True
    Case "hideedit": .mnuEdit.Visible = False
    Case "offfile": .mnuFile.Enabled = False
    Case "ptext2": .mnuP2.Caption = "P two with more text"
    Case "padd": Load .mnuPItem(1): .mnuPItem(1).Caption = "P item 1"
    Case "padd2": Load .mnuPItem(2): .mnuPItem(2).Caption = "P item 2"
    Case "pdrop": Unload .mnuPItem(1)
    Case "phide1": .mnuP1.Visible = False
    Case "poff1": .mnuP1.Enabled = False
    Case "many"
        For i = 1 To 30
            Load .mnuItem(1): .mnuItem(1).Caption = "Item " & i
            .mnuTwo.Caption = "Two " & i: .mnuTwo.Checked = Not .mnuTwo.Checked: .mnuThree.Enabled = (i Mod 2) = 0
            Unload .mnuItem(1)
        Next
    Case "back"
        If .mnuItem.Count > 2 Then Unload .mnuItem(2)
        If .mnuItem.Count > 1 Then Unload .mnuItem(1)
        If .mnuSItem.Count > 1 Then Unload .mnuSItem(1)
        If .mnuPItem.Count > 2 Then Unload .mnuPItem(2)
        If .mnuPItem.Count > 1 Then Unload .mnuPItem(1)
        .mnuFile.Caption = "&File": .mnuEdit.Caption = "&Edit": .mnuTwo.Caption = "&Two": .mnuSub.Caption = "&Sub": .mnuS1.Caption = "S one": .mnuP2.Caption = "P two"
        .mnuFile.Enabled = True: .mnuEdit.Visible = True: .mnuPop.Visible = False: .mnuThree.Visible = True: .mnuThree.Enabled = True: .mnuThree.Checked = False
        .mnuTwo.Enabled = True: .mnuTwo.Checked = False: .mnuSub.Enabled = True: .mnuSub.Visible = True: .mnuP1.Visible = True: .mnuP1.Enabled = True
    Case Else: Ev "unknown change " & Name
    End Select
    End With
    Exit Sub
Bad:
    Ev Name & " error " & Err.Number
End Sub

Private Function Than(ByVal A As Long, ByVal B As Long, ByVal More As String, ByVal Less As String) As String
    If A > B Then Than = " " & More
    If A < B Then Than = " " & Less
End Function

' The events since the last time, how many menus are open and how the newest has changed; then what Windows knows of them.
Private Sub Look(ByVal Mark As String)
    Dim s As String
    LookAtPopups
    s = "  " & Mark & " " & PopCount & " open"
    If PopCount > 0 And PopCount = mPops Then s = s & Than(PopWide(PopCount - 1), mWide, "wider", "narrower") & Than(PopHigh(PopCount - 1), mHigh, "higher", "lower")
    If PopCount > 0 Then mWide = PopWide(PopCount - 1): mHigh = PopHigh(PopCount - 1)
    mPops = PopCount
    If mEvents <> "" Then s = s & "; " & mEvents
    mEvents = ""
    If Inside() <> "" Then s = s & " ::" & Inside()
    Say s
End Sub

Public Sub NextStep()
    Dim s As String, p As Long
    If mWait > 0 Then
        mWait = mWait - 1
        If mNow = 0 And mName = "" And mWait = 7 Then ToFront
        If mNow = 0 And mName = "" And mWait = 2 Then MouseTo 5, 5
        Exit Sub
    End If
    If Not InFront() Then Say "the program is not in front": Close #mFile: End
    If mSteps = "" Then
        If mName <> "" Then
            LookAtPopups
            If PopCount > 0 Or FOpen.tmrPop.Enabled Then
                mTries = mTries + 1
                If mTries > 30 Then Say "the menu does not close": Close #mFile: End
                Key 27: mWait = 1: Exit Sub
            End If
            mTries = 0
            Look "end"
            Change1 "back"
            mEvents = ""
            mName = ""
            mWait = 1
            Exit Sub
        End If
        If mNow = mCount Then
#If Win64 Or Linux Then
            If Not mThreads And Trim$(Command$) <> "timer" Then mThreads = True: mNow = 0: Say "---- the same, each change by a thread of its own": Exit Sub
#End If
            FOpen.tmrStep.Enabled = False
            Say "end"
            Close #mFile
            Unload FOpen
            Exit Sub
        End If
        p = InStr(mCases(mNow), "|")
        mName = Left$(mCases(mNow), p - 1)
        mSteps = Mid$(mCases(mNow), p + 1)
        mNow = mNow + 1
        mPops = 0
        Say mName
        FOpen.Caption = mNow & " " & mName
        LookBefore
        Exit Sub
    End If
    p = InStr(mSteps & " ", " ")
    s = Left$(mSteps, p - 1)
    mSteps = Mid$(mSteps, p + 1)
    mWait = 1
    Select Case Left$(s, 1)
    Case "F": Key 70, 18: mWait = 3
    Case "P": FOpen.tmrPop.Enabled = True: mWait = 3
    Case "d": Key 40: mWait = 0
    Case "u": Key 38: mWait = 0
    Case "l": Key 37
    Case "r": Key 39: mWait = 2
    Case "e": Key 13
    Case "x": Key 27: mWait = 0
    Case "c": Press
    Case "w"
    Case "m": MouseToRow Val(Mid$(s, 2, 1)), Val(Mid$(s, 4))
    Case "?": Look "?": mWait = 0
    Case "!": Change Mid$(s, 2)
    End Select
End Sub

' The program has to be the one that gets the keys: a click on the title of its form, which nothing may cover.
Private Sub ToFront()
    MouseTo FOpen.Left / Screen.TwipsPerPixelX + 60, FOpen.Top / Screen.TwipsPerPixelY + 14
    Press
End Sub

Sub Main()
    mFile = FreeFile
    Open App.Path & "/open.txt" For Output As #mFile
    Cases
#If Win64 Or Linux Then
    mThreads = (Trim$(Command$) = "threads")
#End If
    FOpen.Show
    mWait = 10
    mName = ""
    FOpen.tmrStep.Enabled = True
End Sub
