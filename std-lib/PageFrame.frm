VERSION 5.00
Begin VB.Form PageFrame 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Property Pages"
   ClientHeight    =   3900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3900
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox picArea 
      Height          =   2700
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   5700
      BorderStyle     =   0  'None
      TabStop         =   0   'False
   End
   Begin VB.PictureBox picTabs 
      Height          =   345
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   5700
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      ScaleMode       =   3  'Pixel
   End
   Begin VB.CommandButton cmdOK 
      Height          =   345
      Left            =   2100
      TabIndex        =   2
      Top             =   3420
      Width           =   1125
      Caption         =   "OK"
      Default         =   -1  'True
   End
   Begin VB.CommandButton cmdCancel 
      Height          =   345
      Left            =   3300
      TabIndex        =   3
      Top             =   3420
      Width           =   1125
      Cancel          =   -1  'True
      Caption         =   "Cancel"
   End
   Begin VB.CommandButton cmdApply 
      Height          =   345
      Left            =   4500
      TabIndex        =   4
      Top             =   3420
      Width           =   1125
      Caption         =   "&Apply"
      Enabled         =   0   'False
   End
   Begin VB.CommandButton cmdHelp 
      Height          =   345
      Left            =   4500
      TabIndex        =   5
      Top             =   3420
      Width           =   1125
      Caption         =   "Help"
      Visible         =   0   'False
   End
End
Attribute VB_Name = "PageFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The dialog of Control.ShowPropertyPages: a tab for each property page, OK, Cancel, Apply (compiler/DESIGN.md "Property pages").
Option Explicit

Private mPages As Collection      ' the pages, and what each stands on
Private mBoxes As Collection
Private mNow As Long              ' the one that is seen, from 1
Private mSeen() As Boolean        ' it was seen since the dialog came up
Private mWaiting As LongLong      ' the window of the IDE that waits, when this is the designer's
Private mEdge() As Long           ' where tab i begins, in pixels; the last: where all end

' The pages in List, for the UserControl Inside; the window Owner waits.
Friend Sub OpenFor(ByVal Inside As UserControl, ByVal List As Collection, ByVal Owner As LongLong)
    Dim p As PropertyPage, b As PageBox, one As Collection, wide As Long, high As Long, i As Long, last As Long
    Ready
    StyleFonts Me
    Set mPages = List
    Set mBoxes = New Collection
    Set one = New Collection
    one.Add Inside
    For Each p In mPages
        p.Watch AddressOf Pages.PageTells, ObjPtr(Me), Inside.LooksOf
        Set b = New PageBox
        b.TakePage p
        b.Attach picArea, "Page" & (mBoxes.Count + 1)
        b.StartSize
        b.OwnShown = False
        b.Built
        mBoxes.Add b
        b.TabIndex = mBoxes.Count            ' (between the tabs and OK)
        If HasHelp(p) Then cmdHelp.Visible = True
        If b.TwipsWidth > wide Then wide = b.TwipsWidth
        If b.TwipsHeight > high Then high = b.TwipsHeight
    Next
    ' (before the pages show colors of the control)
    DressPage Me
    For Each p In mPages
        DressPage p
    Next
    For Each p In mPages
        p.TakeControls one
    Next
    ReDim mSeen(0 To mPages.Count)
    MeasureTabs
    If picTabs.ScaleX(mEdge(mPages.Count) + 4, vbPixels, vbTwips) > wide Then wide = picTabs.ScaleX(mEdge(mPages.Count) + 4, vbPixels, vbTwips)
    i = IIf(cmdHelp.Visible, 4, 3)
    If wide < cmdOK.Width * i + 90 * i + 30 Then wide = cmdOK.Width * i + 90 * i + 30
    picArea.Move 135, 450, wide, high
    picTabs.Move 90, 90, wide + 90, 345
    Me.Move 0, 0, wide + 270 + Me.Width - ScaleWidth, picArea.Top + high + 45 + 120 + cmdOK.Height + 120 + Me.Height - ScaleHeight
    last = picArea.Left + wide + 30 - cmdApply.Width
    cmdHelp.Move last, picArea.Top + high + 45 + 120
    If cmdHelp.Visible Then last = last - 90 - cmdApply.Width
    cmdApply.Move last, cmdHelp.Top
    cmdCancel.Move cmdApply.Left - 90 - cmdCancel.Width, cmdApply.Top
    cmdOK.Move cmdCancel.Left - 90 - cmdOK.Width, cmdApply.Top
    If ProjectLive <> 0 Then mWaiting = Owner
    PutOver Owner
    ShowPage 1
    Me.Show vbModal
    ' (closed)
    For Each p In mPages
        p.LetControlsGo
    Next
    Set mBoxes = Nothing
    Set mPages = Nothing
End Sub

' In the middle of the window that waits, but all of it on the screen.
Private Sub PutOver(ByVal Owner As LongLong)
    Dim r(0 To 3) As Long, x As Long, y As Long, w As Long, h As Long
    w = ToPixels(Me.Width): h = ToPixels(Me.Height)
    If Owner <> 0 Then
        Win32.SetWindowLongPtrW Handle, -8, Owner                         ' GWLP_HWNDPARENT
        Win32.GetWindowRect Owner, VarPtr(r(0))
    End If
    If Owner = 0 Then r(0) = PagesPlace(0): r(1) = PagesPlace(1): r(2) = PagesPlace(2): r(3) = PagesPlace(3)
    If r(2) = r(0) Then r(0) = 0: r(1) = 0: r(2) = Win32.GetSystemMetrics(0): r(3) = Win32.GetSystemMetrics(1)
    x = (r(0) + r(2) - w) \ 2: y = (r(1) + r(3) - h) \ 2
    If x + w > Win32.GetSystemMetrics(0) Then x = Win32.GetSystemMetrics(0) - w
    If y + h > Win32.GetSystemMetrics(1) Then y = Win32.GetSystemMetrics(1) - h
    If x < 0 Then x = 0
    If y < 0 Then y = 0
    Me.Move ToTwips(x), ToTwips(y)
End Sub

Friend Sub PageChanged()
    Dim p As PropertyPage, yes As Boolean
    For Each p In mPages
        If p.Changed Then yes = True
    Next
    If cmdApply.Enabled <> yes Then cmdApply.Enabled = yes
End Sub

' As Windows' own dialog, which VB6 uses: leaving a page applies it, and OK and Apply go to every page that was seen, changed or not.
Private Sub ApplyPage(ByVal Number As Long)
    Dim p As PropertyPage
    Set p = mPages(Number)
    p.Apply
End Sub

Private Sub ApplyAll()
    Dim i As Long
    For i = 1 To mPages.Count
        If mSeen(i) Then ApplyPage i
    Next
    PageChanged
End Sub

Private Sub ShowPage(ByVal Number As Long)
    Dim b As PageBox, was As PageBox, inTabs As Boolean
    If Number < 1 Then Number = mPages.Count
    If Number > mPages.Count Then Number = 1
    If Number = mNow Then Exit Sub
    If mNow > 0 Then ApplyPage mNow
    inTabs = ActiveControl Is picTabs
    Set b = mBoxes(Number)
    b.Visible = True
    If mNow > 0 Then Set was = mBoxes(mNow): was.Visible = False
    mNow = Number
    mSeen(mNow) = True
    PageChanged
    cmdHelp.Enabled = HasHelp(mPages(mNow))
    DrawTabs
    If Me.Visible And Not inTabs Then b.Enter False
End Sub

Private Sub Form_Activate()
    Dim b As PageBox
    Set b = mBoxes(mNow)
    If b.CanFocus() Then b.Enter False
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If (Shift And 2) = 0 Then Exit Sub
    If KeyCode = 34 Or (KeyCode = 9 And Shift = 2) Then ShowPage mNow + 1: KeyCode = 0
    If KeyCode = 33 Or (KeyCode = 9 And Shift = 3) Then ShowPage mNow - 1: KeyCode = 0
End Sub

' (Windows gives the focus to the window that waits only if it can take it at that moment; else to another program)
Private Sub Form_Unload(Cancel As Integer)
    Dim rc As Long
    If ProjectLive <> 0 Then If mWaiting <> 0 Then rc = Win32.EnableWindow(mWaiting, 1): OtherWindows.HandBack mWaiting
End Sub

Private Sub cmdOK_Click()
    ApplyAll
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

' Help for the page, as with F1: the topic HelpContextID in the program's help file.
Private Function HasHelp(ByVal Page As PropertyPage) As Boolean
    HasHelp = (Page.HelpContextID <> 0 And App.HelpFile <> "")
End Function

Private Sub cmdHelp_Click()
    Dim p As PropertyPage
    Set p = mPages(mNow)
    OtherWindows.ShowHelp Handle, App.HelpFile, p.HelpContextID
End Sub

Private Sub cmdApply_Click()
    Dim b As PageBox
    ApplyAll
    If ProjectLive <> 0 Then If LiveApplied <> 0 Then ObjDefault LiveApplied, 0, 0
    Set b = mBoxes(mNow)
    If Not cmdApply.Enabled And b.CanFocus() Then b.Enter False
End Sub

' ---------------------------------------------------------------- the tabs

Private Function Title(ByVal Number As Long) As String
    Dim p As PropertyPage
    Set p = mPages(Number)
    Title = p.Caption
End Function

Private Sub MeasureTabs()
    Dim i As Long
    ReDim mEdge(0 To mPages.Count)
    mEdge(0) = 2
    For i = 1 To mPages.Count
        mEdge(i) = mEdge(i - 1) + picTabs.TextWidth(Title(i)) + 14
    Next
End Sub

Private Sub DrawTabs()
    Dim i As Long, x1 As Long, x2 As Long, h As Long, r(0 To 3) As Long
    picTabs.Cls
    h = picTabs.ScaleHeight
    If PagesDress <> 0 Then
        picTabs.Line (0, h - 1)-(picTabs.ScaleWidth, h - 1), PagesColor(2)
        For i = 1 To mPages.Count
            If i = mNow Then
                picTabs.Line (mEdge(i - 1), 0)-(mEdge(i) - 1, h - 1), PagesColor(2), B
                picTabs.Line (mEdge(i - 1) + 1, 1)-(mEdge(i) - 2, h - 1), PagesColor(3), BF
                picTabs.Line (mEdge(i - 1), 0)-(mEdge(i) - 1, 1), PagesColor(4), BF
            End If
            picTabs.CurrentX = mEdge(i - 1) + 7: picTabs.CurrentY = 4
            picTabs.Print Title(i);
        Next
        If ActiveControl Is picTabs Then r(0) = mEdge(mNow - 1) + 3: r(1) = 3: r(2) = mEdge(mNow) - 3: r(3) = h - 2: Win32.DrawFocusRect picTabs.hDC, VarPtr(r(0))
        picTabs.Refresh
        Exit Sub
    End If
    If StylesOn(picTabs.Handle) Then
        For i = 1 To mPages.Count
            r(0) = mEdge(i - 1): r(1) = IIf(i = mNow, 0, 2): r(2) = mEdge(i): r(3) = h
            DrawStyled picTabs.Handle, picTabs.hDC, "Tab", 1, IIf(i = mNow, 3, 1), VarPtr(r(0))        ' TABP_TABITEM: TIS_SELECTED, TIS_NORMAL
            picTabs.CurrentX = r(0) + 7: picTabs.CurrentY = IIf(i = mNow, 3, 4)
            picTabs.Print Title(i);
        Next
        If ActiveControl Is picTabs Then r(0) = mEdge(mNow - 1) + 3: r(1) = 3: r(2) = mEdge(mNow) - 3: r(3) = h - 2: Win32.DrawFocusRect picTabs.hDC, VarPtr(r(0))
        picTabs.Refresh
        Exit Sub
    End If
    For i = 1 To mPages.Count
        If i <> mNow Then DrawTab mEdge(i - 1), 3, mEdge(i) - 1, h, i
    Next
    picTabs.Line (0, h - 1)-(picTabs.ScaleWidth, h - 1), vb3DHighlight
    x1 = mEdge(mNow - 1) - 2: x2 = mEdge(mNow) + 1
    picTabs.Line (x1, 1)-(x2, h - 1), vbButtonFace, BF
    DrawTab x1, 1, x2, h, mNow
    If Not ActiveControl Is picTabs Then Exit Sub
    r(0) = x1 + 4: r(1) = 4: r(2) = x2 - 3: r(3) = h - 2
    Win32.DrawFocusRect picTabs.hDC, VarPtr(r(0))
    picTabs.Refresh
End Sub

Private Sub DrawTab(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal H As Long, ByVal Number As Long)
    picTabs.Line (X1, Y1 + 2)-(X1, H), vb3DHighlight
    picTabs.Line (X1 + 1, Y1 + 1)-(X1 + 2, Y1 + 1), vb3DHighlight
    picTabs.Line (X1 + 2, Y1)-(X2 - 2, Y1), vb3DHighlight
    picTabs.Line (X2 - 1, Y1 + 2)-(X2 - 1, H - 1), vb3DShadow
    picTabs.Line (X2, Y1 + 2)-(X2, H - 1), vb3DDKShadow
    picTabs.PSet (X2 - 1, Y1 + 1), vb3DDKShadow
    picTabs.CurrentX = X1 + (X2 - X1 - picTabs.TextWidth(Title(Number))) \ 2
    picTabs.CurrentY = Y1 + 3
    picTabs.Print Title(Number);
End Sub

Private Sub picTabs_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Long
    If Button <> 1 Then Exit Sub
    For i = 1 To mPages.Count
        If X >= mEdge(i - 1) And X < mEdge(i) Then ShowPage i: Exit Sub
    Next
End Sub

Private Sub picTabs_KeyDown(KeyCode As Integer, Shift As Integer)
    If Shift <> 0 Then Exit Sub
    If KeyCode = vbKeyRight Or KeyCode = vbKeyDown Then ShowPage mNow + 1
    If KeyCode = vbKeyLeft Or KeyCode = vbKeyUp Then ShowPage mNow - 1
End Sub

Private Sub picTabs_GotFocus()
    DrawTabs
End Sub

Private Sub picTabs_LostFocus()
    DrawTabs
End Sub

' The edge of what the pages are on.
Private Sub Form_Paint()
    Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long
    x1 = picArea.Left - 45: y1 = picArea.Top - 15: x2 = picArea.Left + picArea.Width + 30: y2 = picArea.Top + picArea.Height + 30
    If PagesDress <> 0 Then Line (x1, y1 - 15)-(x2, y2), PagesColor(2), B: Exit Sub
    If StylesOn(Handle) Then Line (x1, y1 - 15)-(x2, y2), vb3DShadow, B: Exit Sub
    Line (x1, y1)-(x1, y2), vb3DHighlight
    Line (x2, y1)-(x2, y2 + 15), vb3DDKShadow
    Line (x1, y2)-(x2, y2), vb3DDKShadow
    Line (x2 - 15, y1)-(x2 - 15, y2), vb3DShadow
    Line (x1 + 15, y2 - 15)-(x2, y2 - 15), vb3DShadow
End Sub
