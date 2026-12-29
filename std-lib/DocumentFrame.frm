VERSION 5.00
Begin VB.Form DocumentFrame 
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   KeyPreview      =   -1  'True
   ScaleHeight     =   3600
   ScaleWidth      =   4800
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picBar 
      Height          =   435
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   4800
      Align           =   1  'Align Top
      BorderStyle     =   0  'None
      TabStop         =   0   'False
      Begin VB.CommandButton cmdBack 
         Height          =   345
         Left            =   45
         TabIndex        =   1
         Top             =   45
         Width           =   960
         Caption         =   "Back"
         TabStop         =   0   'False
         ToolTipText     =   "Alt+Left"
      End
      Begin VB.CommandButton cmdForward 
         Height          =   345
         Left            =   1050
         TabIndex        =   2
         Top             =   45
         Width           =   960
         Caption         =   "Forward"
         TabStop         =   0   'False
         ToolTipText     =   "Alt+Right"
      End
   End
End
Attribute VB_Name = "DocumentFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The window that a UserDocument is in, and those that it goes to with Hyperlink (compiler/DESIGN.md "User documents").
Option Explicit

Private mView As DocumentView
Private mTrail As Collection      ' the documents (DocBox) in the order that the user went through them; one can be there more than once
Private mAt As Long               ' the place of the one that is seen, from 1
Private mNow As DocBox            ' and it

Private Sub Form_Load()
    Set mTrail = New Collection
    Set mView = New DocumentView
    mView.Attach Me, "View"
    mView.BorderStyle = 0
    mView.TabStop = False
    mView.PutSize 0, 0, ScaleWidth, ScaleHeight
    mView.Built
End Sub

Friend Property Get View() As DocumentView
    Set View = mView
End Property

' The document that is seen.
Friend Property Get Doc() As UserDocument
    If Not mNow Is Nothing Then Set Doc = mNow.Doc
End Property

Friend Function IsNow(ByVal Document As UserDocument) As Boolean
    If Not mNow Is Nothing Then IsNow = (Document Is mNow.Doc)
End Function

' ---------------------------------------------------------------- documents come and go

' A document that begins: it is loaded, and hidden until ShowDocument or Travel.
Friend Sub TakeDocument(ByVal Document As UserDocument)
    Dim b As DocBox, n As Long, what As String, from As String
    Set b = New DocBox
    b.TakeDocument Document
    b.Title = TitleOfDocument(Document)
    On Error GoTo failed
    b.Attach mView, TypeName(Document)
    b.StartSize
    b.Built
    Exit Sub
failed:
    n = Err.Number: what = Err.Description: from = Err.Source
    If b Is mNow Then Set mNow = Nothing: Set mTrail = New Collection: mAt = 0
    If Handle <> 0 Then DropControl b
    Err.Raise n, from, what
End Sub

' Its Initialize is done. The window is as large as its first document wants.
Friend Sub Arrives(ByVal Box As DocBox)
    If Not mNow Is Nothing Then Exit Sub
    Set mNow = Box
    mTrail.Add Box
    mAt = 1
    Caption = Box.Title
    Box.Doc.ShowMenus
    FitTo Box.Doc.FirstWide, Box.Doc.FirstHigh
End Sub

' It ends: its menus may not stay in the window.
Friend Sub Leaves(ByVal Box As DocBox)
    If Not Box Is mNow Then Exit Sub
    Set mNow = Nothing                             ' (it hears no more of the window's size)
    If Handle <> 0 Then Win32.SetMenu Handle, 0
End Sub

' UserDocument.Show.
Friend Sub ShowDocument(ByVal Document As UserDocument, Modal As Variant, OwnerForm As Variant)
    Dim i As Long, b As DocBox
    For i = mAt To 1 Step -1
        Set b = mTrail(i)
        If b.Doc Is Document Then Exit For
    Next
    If i = 0 Then
        For i = mTrail.Count To mAt + 1 Step -1
            Set b = mTrail(i)
            If b.Doc Is Document Then Exit For
        Next
    End If
    GoToPlace i
    If Handle = 0 Then Exit Sub
    mNow.Visible = True
    Me.Show Modal, OwnerForm
End Sub

' It goes to another window with all that is on it.
Friend Function LetDocumentGo() As DocBox
    Set LetDocumentGo = mNow
    LetGo mNow
    Set mNow = Nothing
    Win32.SetMenu Handle, 0
    Set mTrail = New Collection
    mAt = 0
End Function

Friend Property Get Documents() As Long
    Dim c As Control
    For Each c In Items
        If TypeOf c Is DocBox Then Documents = Documents + 1
    Next
End Property

' ---------------------------------------------------------------- Hyperlink, Back and Forward

Friend Function Travel(ByVal How As Long, ByVal Target As String) As Boolean
    Dim name As String, file As String, d As UserDocument, b As DocBox, c As Control, f As DocumentFrame
    If mNow Is Nothing Then Exit Function
    If How <> 0 Then
        If mAt + How < 1 Or mAt + How > mTrail.Count Then Exit Function
        Travel = True
        GoToPlace mAt + How
        Exit Function
    End If
    If Not FindDocument(Target, name, file) Then Exit Function
    For Each c In Items
        If TypeOf c Is DocBox Then
            Set b = c
            If StrComp(b.Doc.FileName, file, vbTextCompare) = 0 And LCase$(TypeName(b.Doc)) = name Then Exit For
            Set b = Nothing
        End If
    Next
    If b Is Nothing Then
        ' (the one that has the name may be about another file)
        Set d = Ask(name, file, False)
        If d Is Nothing Then Exit Function
        If StrComp(d.FileName, file, vbTextCompare) <> 0 Then Set d = Ask(name, file, True)
        If Handle = 0 Then Travel = True: Exit Function
        Set f = d.WindowOf
        If Not f Is Me Then
            If f.Visible Or f.Documents > 1 Then f.ShowDocument d, vbModeless, Nothing: Travel = True: Exit Function
            ' (it was loaded, but never shown)
            Set b = f.LetDocumentGo()
            b.ComeTo mView
            d.MovedTo mView.Handle
            f.UnloadNow vbFormCode
        Else
            Set b = d.Host()
        End If
    End If
    Travel = True
    If b Is mNow Then Exit Function
    ForgetForward b
    If Handle = 0 Then Exit Function
    mTrail.Add b
    GoToPlace mAt + 1
End Function

' The program's document Name, for the file File, in this window if it is made now.
Private Function Ask(ByVal Name As String, ByVal File As String, ByVal Fresh As Boolean) As UserDocument
    GoingFrom = ObjPtr(Me): GoingFor = File
    Set Ask = mNow.Doc.[@doc](Name, Fresh)
    GoingFrom = 0: GoingFor = ""
End Function

' The documents after this one are gone from the way; those that are nowhere else on it end, but for Kept, which comes next.
Private Sub ForgetForward(ByVal Kept As DocBox)
    Dim b As DocBox, o As DocBox, stays As Boolean
    Do While mTrail.Count > mAt
        Set b = mTrail(mTrail.Count)
        mTrail.Remove mTrail.Count
        stays = (b Is Kept)
        For Each o In mTrail
            If o Is b Then stays = True
        Next
        If Not stays Then DropControl b
        If Handle = 0 Then Exit Sub
    Loop
End Sub

' The document at that place of the way is seen instead of the one now.
Private Sub GoToPlace(ByVal Place As Long)
    Dim old As DocBox, b As DocBox, ok As Boolean
    If Place = mAt Then Exit Sub
    Set old = mNow
    Set b = mTrail(Place)
    ok = old.Doc.SaveNow(True, False)
    If Handle = 0 Then Exit Sub
    mAt = Place
    old.Title = Caption
    old.KeepFocus
    Set mNow = b
    Caption = b.Title
    b.Doc.ShowMenus
    ShowBar
    b.Doc.LayOut
    If Handle = 0 Then Exit Sub
    b.Visible = True
    old.Visible = False                            ' (Hide)
    If Handle = 0 Then Exit Sub
    If Me.Visible Then b.EnterAgain
    ' (now: a button that has the focus gives it to something else when it is disabled)
    If Handle = 0 Then Exit Sub
    cmdBack.Enabled = mAt > 1
    cmdForward.Enabled = mAt < mTrail.Count
End Sub

' Back and Forward are there as soon as there is somewhere to go. The window grows by them.
Private Sub ShowBar()
    If picBar.Visible Or mTrail.Count < 2 Then Exit Sub
    picBar.Visible = True
    If WindowState = 0 Then Me.Height = Me.Height + picBar.Height Else PlaceView
End Sub

Private Sub cmdBack_Click()
    Dim went As Boolean
    went = Travel(-1, "")
End Sub

Private Sub cmdForward_Click()
    Dim went As Boolean
    went = Travel(1, "")
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If Shift <> 4 Or (KeyCode <> 37 And KeyCode <> 39) Then Exit Sub
    If Travel(KeyCode - 38, "") Then KeyCode = 0
End Sub

' ---------------------------------------------------------------- the window

Private Sub PlaceView()
    Dim y As Long
    If picBar.Visible Then y = picBar.Height
    mView.Dock 0, y, ScaleWidth, IIf(ScaleHeight > y, ScaleHeight - y, 0)
    If Not mNow Is Nothing Then mNow.Doc.LayOut
End Sub

Private Sub Form_Resize()
    If WindowState <> 1 Then PlaceView
End Sub

' The viewport is to be W x H pixels, if the screen has room for that and the scroll bars that it then has.
Friend Sub FitTo(ByVal W As Long, ByVal H As Long)
    Dim i As Long, r(0 To 3) As Long, c(0 To 3) As Long
    If WindowState <> 0 Then Exit Sub
    Doc.AddBars W, H
    If picBar.Visible Then H = H + ToPixels(picBar.Height)
    If W > Win32.GetSystemMetrics(16) Then W = Win32.GetSystemMetrics(16)                  ' SM_CXFULLSCREEN, SM_CYFULLSCREEN
    If H > Win32.GetSystemMetrics(17) Then H = Win32.GetSystemMetrics(17)
    ' (a menu bar may need more lines in another width)
    For i = 1 To 3
        Win32.GetWindowRect Handle, VarPtr(r(0))
        Win32.GetClientRect Handle, VarPtr(c(0))
        If c(2) = W And c(3) = H Then Exit For
        Win32.SetWindowPos Handle, 0, 0, 0, r(2) - r(0) + W - c(2), r(3) - r(1) + H - c(3), 22       ' SWP_NOMOVE, SWP_NOZORDER, SWP_NOACTIVATE
    Next
    ReadArea
    PlaceView
End Sub

' What was changed is saved first.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim b As DocBox, i As Long
    For i = 1 To Items.Count
        If TypeOf Items(i) Is DocBox Then
            Set b = Items(i)
            If Not b.Doc.SaveNow(UnloadMode <> vbAppWindows, True) Then Cancel = 1: Exit Sub
        End If
    Next
End Sub

' ---------------------------------------------------------------- the menus of the document are the window's

Friend Property Get HasMenus() As Boolean
    If Not mNow Is Nothing Then HasMenus = Not mNow.Doc.Menus Is Nothing
End Property

Friend Function Shortcut(ByVal Keys As Long) As Boolean
    Shortcut = mNow.Doc.Menus.Shortcut(Keys)
End Function

Friend Function BarShown() As MenuBar
    If Not mNow Is Nothing Then Set BarShown = mNow.Doc.Menus
End Function

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim b As MenuBar
    If Msg = 273 And L = 0 And (W And &HFFFF0000^) = 0 Then                                ' WM_COMMAND
        Set b = BarShown()
        If Not b Is Nothing Then b.Chosen CLng(W): OnMessage = True: Exit Function
    ElseIf Msg = 279 And (L And &H10000) = 0 And PopupForm = 0 Then                        ' WM_INITMENUPOPUP
        Set b = BarShown()
        If Not b Is Nothing Then b.Opening W
    End If
    OnMessage = FormMessage(Msg, W, L, Result)
End Function
