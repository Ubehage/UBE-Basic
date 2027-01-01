VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Designer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A form that is being designed: its tree, what is selected, every command that changes it, and the steps for Undo. It has no window; FormBox
' shows it, and the tests use it as the windows do (ide/DESIGN.md "The designer"). Places are given in twips here, from the inner corner of
' what the control stands on; the file has them in the units of that box.
Option Explicit

Public Event Changed()                                              ' the head is another one
Public Event Fitted()                                               ' and once more: controls chose a size themselves (Fit)
Public Event Picked()                                               ' the selection is another one
Public Event Asking(ByVal Name As String, ByRef Yes As Boolean)     ' "You already have a control named ...": make a control array?

' A property that only its control knows gets a value: Taken when the live control has got it and WriteOwn has put its lines; Problem: what it says.
Public Event OwnSet(ByVal It As FormItem, ByVal Name As String, ByVal Value As Variant, ByRef Taken As Boolean, ByRef Problem As String)

Public Tree As FormTree
Public Bin As FormBin
Public BinName As String            ' the file of new pieces, as the head names it: Form1.frx
Public GridX As Long                ' twips
Public GridY As Long
Public ToGrid As Boolean
Public Respelled As String          ' while Changed is raised: a name that got other capitals; the code follows
Public Newest As FormItem           ' while Changed is raised: a control that AddControl has just made
Public MayFit As Boolean            ' while Changed is raised for a command: controls that choose a size themselves may say so

Private mHead As String
Private mPicked As Collection       ' FormItem; the last one is the one that the others follow. Empty: the form
Private mNames As String            ' their names, before the command that runs
Private mFrameW(0 To 5) As Long     ' per BorderStyle what the frame of a window adds, and where its inside begins
Private mFrameH(0 To 5) As Long
Private mFrameX(0 To 5) As Long
Private mFrameY(0 To 5) As Long

Private Type DesignStep
    Head As String
    Names As String                 ' what was selected
    Label As String
    Key As String                   ' steps of the same key become one
End Type
Private mSteps() As DesignStep      ' the heads before the changes, then those that were undone
Private mNow As Long
Private mCount As Long
Private mJoin As Boolean            ' the next change may join the last one

Private Const BAD_VALUE As String = "Invalid property value"

Private Sub Class_Initialize()
    Dim k As Long
    Set mPicked = New Collection
    Set Bin = New FormBin
    ReDim mSteps(0 To 31)
    GridX = 120: GridY = 120: ToGrid = True
    For k = 1 To 5
        PutFrame k, 240, 585, 120, 465
    Next
End Sub

' What the system's frame adds to the inside of a window of this BorderStyle, in twips.
Public Sub PutFrame(ByVal BorderStyle As Long, ByVal W As Long, ByVal H As Long, ByVal X As Long, ByVal Y As Long)
    mFrameW(BorderStyle) = W: mFrameH(BorderStyle) = H: mFrameX(BorderStyle) = X: mFrameY(BorderStyle) = Y
End Sub

' ---------------------------------------------------------------- the head

' "" or why it cannot be shown.
Public Function Take(ByVal NewHead As String) As String
    Dim t As FormTree
    Set t = New FormTree
    Take = t.Take(NewHead)
    If Take <> "" Then Exit Function
    If Not IsRootClass(t.Root.OwnClass1) Then Take = t.Root.Class & " is not a form": Exit Function
    Set Tree = t
    mHead = NewHead
    Set mPicked = New Collection
    mNames = ""
End Function

Public Property Get Head() As String
    Head = mHead
End Property

' Everything is drawn anew from the same head: Bin has other pieces now. The steps for Undo stay.
Public Sub Refresh()
    Dim s As String, names As String
    names = PickedNames()
    s = Take(mHead)
    PickNames names
    RaiseEvent Changed
    RaiseEvent Picked
End Sub

Public Property Get Root() As FormItem
    Set Root = Tree.Root
End Property

' What was changed in the tree becomes a step.
Private Sub Commit(ByVal Label As String, Optional ByVal Key As String)
    Dim h As String, isSame As Boolean
    h = Tree.Text()
    If h = mHead Then mNames = PickedNames(): Exit Sub
    If Key <> "" And mJoin And mNow > 0 Then isSame = (mSteps(mNow - 1).Key = Key)
    If Not isSame Then
        If mNow > UBound(mSteps) Then ReDim Preserve mSteps(0 To mNow * 2)
        mSteps(mNow).Head = mHead: mSteps(mNow).Names = mNames: mSteps(mNow).Label = Label: mSteps(mNow).Key = Key
        mNow = mNow + 1
    End If
    mCount = mNow
    mJoin = True
    mHead = h
    mNames = PickedNames()
    MayFit = True
    RaiseEvent Changed
    MayFit = False
    If mHead <> h Then RaiseEvent Fitted
End Sub

' The tree goes back to the head (a command that failed half way).
Private Sub GiveUp()
    Dim s As String
    s = Tree.Take(mHead)
    PickNames mNames
    ' (the controls are other objects now)
    RaiseEvent Changed
End Sub

Private Function PickedNames() As String
    Dim it As FormItem
    For Each it In mPicked
        PickedNames = PickedNames & it.FullName & vbLf
    Next
End Function

Private Sub PickNames(ByVal Names As String)
    Dim w() As String, k As Long, it As FormItem
    Set mPicked = New Collection
    w = Split(Names, vbLf)
    For k = 0 To UBound(w)
        If w(k) <> "" Then
            Set it = Tree.Named(w(k))
            If Not it Is Nothing Then If Not it Is Tree.Root Then mPicked.Add it
        End If
    Next
    mNames = PickedNames()
End Sub

Public Property Get UndoLabel() As String
    If mNow > 0 Then UndoLabel = mSteps(mNow - 1).Label
End Property

Public Property Get RedoLabel() As String
    If mNow < mCount Then RedoLabel = mSteps(mNow).Label
End Property

Public Sub Undo()
    If mNow = 0 Then Exit Sub
    mNow = mNow - 1
    Exchange mNow
End Sub

Public Sub Redo()
    If mNow = mCount Then Exit Sub
    mNow = mNow + 1
    Exchange mNow - 1
End Sub

Private Sub Exchange(ByVal At As Long)
    Dim h As String, names As String, s As String
    h = mHead: names = mNames
    mHead = mSteps(At).Head
    s = Tree.Take(mHead)
    PickNames mSteps(At).Names
    mSteps(At).Head = h: mSteps(At).Names = names
    mJoin = False
    RaiseEvent Changed
    RaiseEvent Picked
End Sub

' ---------------------------------------------------------------- the selection

Public Property Get PickedCount() As Long
    PickedCount = mPicked.Count
End Property

Public Property Get PickedAt(ByVal Index As Long) As FormItem
    Set PickedAt = mPicked(Index)
End Property

' The one that the others follow; the form when none is selected.
Public Property Get Lead() As FormItem
    If mPicked.Count = 0 Then Set Lead = Tree.Root Else Set Lead = mPicked(mPicked.Count)
End Property

' A menu is selected: it has no place, and only the menu editor takes it away.
Public Property Get MenuPicked() As Boolean
    If mPicked.Count > 0 Then MenuPicked = (Tree.LayerOf(Lead) = 2)
End Property

Public Function IsPicked(ByVal It As FormItem) As Boolean
    Dim c As FormItem
    For Each c In mPicked
        If c Is It Then IsPicked = True: Exit Function
    Next
End Function

Private Sub PickedNow()
    mJoin = False
    mNames = PickedNames()
    RaiseEvent Picked
End Sub

' Only this one; Nothing or the form: no control.
Public Sub Pick(ByVal It As FormItem)
    If It Is Tree.Root Then Set It = Nothing
    If It Is Nothing Then
        If mPicked.Count = 0 Then Exit Sub
    ElseIf mPicked.Count = 1 Then
        If mPicked(1) Is It Then Exit Sub
    End If
    Set mPicked = New Collection
    If Not It Is Nothing Then mPicked.Add It
    PickedNow
End Sub

' It is one of several: added, taken out, or (Leading) made the one that the others follow. All stand on the same box.
Public Sub PickAlso(ByVal It As FormItem, Optional ByVal Leading As Boolean)
    Dim k As Long
    If It Is Tree.Root Then Exit Sub
    If mPicked.Count > 0 Then If Not mPicked(1).Parent Is It.Parent Then Pick It: Exit Sub
    For k = 1 To mPicked.Count
        If mPicked(k) Is It Then
            If Leading And k = mPicked.Count Then Exit Sub
            mPicked.Remove k
            If Leading Then mPicked.Add It
            PickedNow
            Exit Sub
        End If
    Next
    mPicked.Add It
    PickedNow
End Sub

' All on Box that the frame touches; Also: besides what is selected.
Public Sub PickInside(ByVal Box As FormItem, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double, Optional ByVal Also As Boolean)
    Dim c As FormItem, cx As Double, cy As Double, cw As Double, ch As Double, k As Long
    If Also And mPicked.Count > 0 Then If Not mPicked(1).Parent Is Box Then Also = False
    If Not Also Then Set mPicked = New Collection
    For k = Box.Kids.Count To 1 Step -1
        Set c = Box.Kids(k)
        If Tree.LayerOf(c) < 2 Then
            GetPlace c, cx, cy, cw, ch
            If cx <= X + W And cx + cw >= X And cy <= Y + H And cy + ch >= Y Then If Not IsPicked(c) Then mPicked.Add c
        End If
    Next
    PickedNow
End Sub

Public Sub PickAll()
    Dim box As FormItem, c As FormItem
    If mPicked.Count = 0 Then Set box = Tree.Root Else Set box = mPicked(1).Parent
    Set mPicked = New Collection
    For Each c In box.Kids
        If Tree.LayerOf(c) < 2 Then mPicked.Add c
    Next
    PickedNow
End Sub

' The Tab key: the next control in the order of TabIndex, those without one after them.
Public Sub PickNext(ByVal Back As Boolean)
    Dim list As Collection, k As Long, at As Long
    Set list = ControlsByTab(True)
    If list.Count = 0 Then Exit Sub
    For k = 1 To list.Count
        If list(k) Is Lead Then at = k
    Next
    at = at + IIf(Back, -1, 1)
    If at < 1 Then at = list.Count
    If at > list.Count Then at = 1
    Pick list(at)
End Sub

' The controls by TabIndex; WithOthers: also those that have none.
Public Function ControlsByTab(ByVal WithOthers As Boolean) As Collection
    Dim it As FormItem, k As Long, n As Double, others As Collection, list As Collection
    Set list = New Collection
    Set others = New Collection
    For Each it In Tree.All()
        If it Is Tree.Root Or Tree.LayerOf(it) = 2 Then
        ElseIf HasTab(it.OwnClass1) Then
            n = it.Num("TabIndex", 100000)
            For k = 1 To list.Count
                If list(k).Num("TabIndex", 100000) > n Then Exit For
            Next
            If k > list.Count Then list.Add it Else list.Add it, , k
        Else
            others.Add it
        End If
    Next
    If WithOthers Then
        For Each it In others
            list.Add it
        Next
    End If
    Set ControlsByTab = list
End Function

' ---------------------------------------------------------------- places

' How many twips a unit of Box is, and what its upper left corner is called.
Public Sub UnitsOf(ByVal Box As FormItem, ByRef UX As Double, ByRef UY As Double, ByRef OX As Double, ByRef OY As Double)
    Dim w As Double, h As Double, c As String
    UX = 1: UY = 1: OX = 0: OY = 0
    c = LCase$(Box.OwnClass1)
    If c = "" Or c = "frame" Or c = "mdiform" Then Exit Sub
    Select Case Box.Num("ScaleMode", 1)
    Case 0
        InnerSize Box, w, h
        If Box.Num("ScaleWidth", 0) <> 0 Then UX = w / Box.Num("ScaleWidth", 0)
        If Box.Num("ScaleHeight", 0) <> 0 Then UY = h / Box.Num("ScaleHeight", 0)
        If UX = 0 Then UX = 1
        If UY = 0 Then UY = 1
        OX = Box.Num("ScaleLeft", 0): OY = Box.Num("ScaleTop", 0)
    Case 2: UX = 20: UY = 20
    Case 3: UX = 15: UY = 15
    Case 4: UX = 120: UY = 240
    Case 5: UX = 1440: UY = 1440
    Case 6: UX = 1440 / 25.4: UY = UX
    Case 7: UX = 1440 / 2.54: UY = UX
    End Select
End Sub

' The inside of a form or a box, in twips.
Public Sub InnerSize(ByVal Box As FormItem, ByRef W As Double, ByRef H As Double)
    Dim x As Double, y As Double, b As Double
    If Box Is Tree.Root Then W = Box.Num("ClientWidth", 4680): H = Box.Num("ClientHeight", 3195): Exit Sub
    GetPlace Box, x, y, W, H
    If LCase$(Box.OwnClass1) = "picturebox" Then
        If Box.Num("BorderStyle", 1) = 1 Then b = IIf(Box.Num("Appearance", 1) = 1, 60, 30)
        W = W - b: H = H - b
    End If
End Sub

' Where It stands on its box, in twips.
Public Sub GetPlace(ByVal It As FormItem, ByRef X As Double, ByRef Y As Double, ByRef W As Double, ByRef H As Double)
    Dim ux As Double, uy As Double, ox As Double, oy As Double, x2 As Double, y2 As Double
    If It.Parent Is Nothing Then X = 0: Y = 0: InnerSize It, W, H: Exit Sub
    If LCase$(It.OwnClass1) = "line" Then
        GetEnds It, X, Y, x2, y2
        W = Abs(x2 - X): H = Abs(y2 - Y)
        If x2 < X Then X = x2
        If y2 < Y Then Y = y2
        Exit Sub
    End If
    UnitsOf It.Parent, ux, uy, ox, oy
    X = (It.Num("Left", 0) - ox) * ux: Y = (It.Num("Top", 0) - oy) * uy
    If LCase$(It.OwnClass1) = "timer" Then W = 420: H = 420: Exit Sub
    W = It.Num("Width", 1215 / Abs(ux)) * Abs(ux): H = It.Num("Height", 495 / Abs(uy)) * Abs(uy)
End Sub

Public Sub GetEnds(ByVal It As FormItem, ByRef X1 As Double, ByRef Y1 As Double, ByRef X2 As Double, ByRef Y2 As Double)
    Dim ux As Double, uy As Double, ox As Double, oy As Double
    UnitsOf It.Parent, ux, uy, ox, oy
    X1 = (It.Num("X1", 0) - ox) * ux: Y1 = (It.Num("Y1", 0) - oy) * uy
    X2 = (It.Num("X2", 0) - ox) * ux: Y2 = (It.Num("Y2", 0) - oy) * uy
End Sub

' A number as VB6 writes it into the file: at most three decimals.
Public Function SizeText(ByVal Number As Double) As String
    Dim s As String
    Number = Fix(Abs(Number) * 1000 + 0.5) / 1000 * Sgn(Number)
    s = Trim$(Str$(Number))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    SizeText = s
End Function

Private Sub PutRow(ByVal It As FormItem, ByVal Name As String, ByVal Text As String, Optional ByVal Note As String)
    It.PutValue Name, Text, Note, Tree.LineEnd
End Sub

Private Sub PutEnds(ByVal It As FormItem, ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double)
    Dim ux As Double, uy As Double, ox As Double, oy As Double
    UnitsOf It.Parent, ux, uy, ox, oy
    PutRow It, "X1", SizeText(X1 / ux + ox): PutRow It, "Y1", SizeText(Y1 / uy + oy)
    PutRow It, "X2", SizeText(X2 / ux + ox): PutRow It, "Y2", SizeText(Y2 / uy + oy)
End Sub

' Writes the place into the lines of It: only what differs, so that no other line changes by rounding.
Private Sub PutPlace(ByVal It As FormItem, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double, Optional ByVal Always As Boolean)
    Dim ux As Double, uy As Double, ox As Double, oy As Double, cx As Double, cy As Double, cw As Double, ch As Double, x1 As Double, y1 As Double, x2 As Double, y2 As Double
    GetPlace It, cx, cy, cw, ch
    If LCase$(It.OwnClass1) = "line" Then
        GetEnds It, x1, y1, x2, y2
        If Abs(X - cx) > 0.5 Or Abs(Y - cy) > 0.5 Then PutEnds It, x1 + X - cx, y1 + Y - cy, x2 + X - cx, y2 + Y - cy
        Exit Sub
    End If
    UnitsOf It.Parent, ux, uy, ox, oy
    If Always Or Abs(cx - X) > 0.5 Then PutRow It, "Left", SizeText(X / ux + ox)
    If Always Or Abs(cy - Y) > 0.5 Then PutRow It, "Top", SizeText(Y / uy + oy)
    If LCase$(It.OwnClass1) = "timer" Then Exit Sub
    If W < 0 Then W = 0
    If H < 0 Then H = 0
    If Not Always And Abs(cw - W) <= 0.5 And Abs(ch - H) <= 0.5 Then Exit Sub
    If Always Or Abs(cw - W) > 0.5 Then PutRow It, "Width", SizeText(W / Abs(ux))
    If Always Or Abs(ch - H) > 0.5 Then PutRow It, "Height", SizeText(H / Abs(uy))
    If It.Has("_ExtentX") Then PutExtent It
    InnerChanged It
End Sub

' The places of the controls on Box, in twips: x, y, w, h (or the ends of a line).
Private Function PlacesOn(ByVal Box As FormItem) As Collection
    Dim c As FormItem, x As Double, y As Double, w As Double, h As Double, list As Collection
    Set list = New Collection
    For Each c In Box.Kids
        If Tree.LayerOf(c) < 2 Then
            If LCase$(c.OwnClass1) = "line" Then GetEnds c, x, y, w, h Else GetPlace c, x, y, w, h
            list.Add x & "|" & y & "|" & w & "|" & h
        End If
    Next
    Set PlacesOn = list
End Function

' The units of Box are others now: the controls stay where they were.
Private Sub PutPlacesOn(ByVal Box As FormItem, ByVal Places As Collection)
    Dim c As FormItem, k As Long, w() As String, inner As Collection
    For Each c In Box.Kids
        If Tree.LayerOf(c) < 2 Then
            k = k + 1
            w = Split(Places(k), "|")
            If LCase$(c.OwnClass1) = "line" Then
                PutEnds c, CDbl(w(0)), CDbl(w(1)), CDbl(w(2)), CDbl(w(3))
            Else
                PutPlace c, CDbl(w(0)), CDbl(w(1)), CDbl(w(2)), CDbl(w(3)), True
            End If
        End If
    Next
End Sub

' The inside of a picture box or a form has another size: its ScaleWidth and ScaleHeight say so. With units of the user's own these stay, and the
' units grow, as when the program runs.
Private Sub InnerChanged(ByVal Box As FormItem)
    Dim w As Double, h As Double, ux As Double, uy As Double, ox As Double, oy As Double, c As String
    c = LCase$(Box.OwnClass1)
    If c <> "picturebox" And Not Box Is Tree.Root Then Exit Sub
    If c = "mdiform" Or Box.Num("ScaleMode", 1) = 0 Then Exit Sub
    InnerSize Box, w, h
    UnitsOf Box, ux, uy, ox, oy
    PutRow Box, "ScaleHeight", SizeText(h / uy)
    PutRow Box, "ScaleWidth", SizeText(w / ux)
End Sub

' Its height follows from its font.
Public Function HasOwnHeight(ByVal It As FormItem) As Boolean
    Select Case LCase$(It.OwnClass1)
    Case "combobox": HasOwnHeight = (It.Num("Style", 0) <> 1)
    Case "drivelistbox": HasOwnHeight = True
    End Select
End Function

Public Function CanSize(ByVal It As FormItem) As Boolean
    CanSize = LCase$(It.OwnClass1) <> "timer"
End Function

Private Function IsLine(ByVal It As FormItem) As Boolean
    IsLine = (LCase$(It.OwnClass1) = "line")
End Function

Public Property Get Locked() As Boolean
    Locked = (Tree.Root.Num("LockControls", 0) <> 0)
End Property

Public Sub PutLocked(ByVal NewLocked As Boolean)
    PutRow Tree.Root, "LockControls", IIf(NewLocked, "-1", ""), "True"
    Commit "Lock Controls"
End Sub

' On the grid, or on whole dots of the screen when the grid does not count.
Public Function Snapped(ByVal Place As Double, ByVal Grid As Long) As Double
    If Not ToGrid Or Grid < 15 Then Grid = 15
    Snapped = OnGrid(Place, Grid)
End Function

Private Function OnGrid(ByVal Place As Double, ByVal Grid As Long) As Double
    OnGrid = Fix(Place / Grid + IIf(Place < 0, -0.5, 0.5)) * Grid
End Function

' Moves all that is selected, in twips.
Public Sub MoveBy(ByVal DX As Double, ByVal DY As Double, Optional ByVal Key As String)
    Dim it As FormItem, x As Double, y As Double, w As Double, h As Double
    If DX = 0 And DY = 0 Then Exit Sub
    For Each it In mPicked
        If it.Num("Align", 0) = 0 Then
            GetPlace it, x, y, w, h
            PutPlace it, x + DX, y + DY, w, h
        End If
    Next
    Commit "Move", Key
End Sub

' Sizes all that is selected.
Public Sub SizeBy(ByVal DW As Double, ByVal DH As Double, Optional ByVal Key As String)
    Dim it As FormItem, x As Double, y As Double, w As Double, h As Double
    If mPicked.Count = 0 Then
        InnerSize Tree.Root, w, h
        SizeForm w + DW, h + DH, Key
        Exit Sub
    End If
    For Each it In mPicked
        If CanSize(it) And Not IsLine(it) Then
            GetPlace it, x, y, w, h
            PutPlace it, x, y, IIf(w + DW < 0, w, w + DW), IIf(h + DH < 0 Or HasOwnHeight(it), h, h + DH)
        End If
    Next
    Dock
    Commit "Size", Key
End Sub

Public Sub PutBox(ByVal It As FormItem, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double)
    Dim cx As Double, cy As Double, cw As Double, ch As Double
    GetPlace It, cx, cy, cw, ch
    If HasOwnHeight(It) Then H = ch: Y = cy
    PutPlace It, X, Y, W, H
    Dock
    Commit "Size"
End Sub

Public Sub PutLineEnds(ByVal It As FormItem, ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double)
    PutEnds It, X1, Y1, X2, Y2
    Commit "Size"
End Sub

' The inside of the form, in twips.
Public Sub SizeForm(ByVal W As Double, ByVal H As Double, Optional ByVal Key As String)
    FormSize W, H
    Dock
    Commit "Size", Key
End Sub

Private Sub FormSize(ByVal W As Double, ByVal H As Double)
    Dim cw As Double, ch As Double, r As FormItem
    Set r = Tree.Root
    If W < 0 Then W = 0
    If H < 0 Then H = 0
    InnerSize r, cw, ch
    If cw = W And ch = H Then Exit Sub
    PutRow r, "ClientHeight", SizeText(H)
    PutRow r, "ClientWidth", SizeText(W)
    ' (what has no frame may have its outside in the file too)
    If r.Has("Height") Then PutRow r, "Height", SizeText(H)
    If r.Has("Width") Then PutRow r, "Width", SizeText(W)
    InnerChanged r
End Sub

' A control that chooses its size itself (a combo box, a list that shows whole lines, a label with AutoSize) has this one now: part of the step
' that MayFit is about.
Public Sub Fit(ByVal It As FormItem, ByVal W As Double, ByVal H As Double)
    Dim x As Double, y As Double, cw As Double, ch As Double
    GetPlace It, x, y, cw, ch
    If Abs(cw - W) < 1 And Abs(ch - H) < 1 Then Exit Sub
    PutPlace It, x, y, W, H
    mHead = Tree.Text()
End Sub

' Puts what is aligned to an edge where the form will have it: top and bottom over the whole length first, then left and right.
Private Sub Dock()
    Dim c As FormItem, pass As Long, x1 As Double, y1 As Double, x2 As Double, y2 As Double, x As Double, y As Double, w As Double, h As Double, k As Long
    InnerSize Tree.Root, x2, y2
    For pass = 1 To 2
        For k = Tree.Root.Kids.Count To 1 Step -1
            Set c = Tree.Root.Kids(k)
            If c.Num("Align", 0) <> 0 And Tree.LayerOf(c) < 2 Then
                GetPlace c, x, y, w, h
                Select Case c.Num("Align", 0)
                Case 1: If pass = 1 Then PutPlace c, x1, y1, x2 - x1, h: y1 = y1 + h
                Case 2: If pass = 1 Then PutPlace c, x1, y2 - h, x2 - x1, h: y2 = y2 - h
                Case 3: If pass = 2 Then PutPlace c, x1, y1, w, y2 - y1: x1 = x1 + w
                Case 4: If pass = 2 Then PutPlace c, x2 - w, y1, w, y2 - y1: x2 = x2 - w
                End Select
            End If
        Next
    Next
End Sub

' ---------------------------------------------------------------- the menu Format

' What: lefts, centers, rights, tops, middles, bottoms, grid.
Public Sub AlignTo(ByVal What As String)
    Dim it As FormItem, x As Double, y As Double, w As Double, h As Double, lx As Double, ly As Double, lw As Double, lh As Double
    If mPicked.Count = 0 Then Exit Sub
    GetPlace Lead, lx, ly, lw, lh
    For Each it In mPicked
        If it.Num("Align", 0) = 0 Then
            GetPlace it, x, y, w, h
            Select Case What
            Case "lefts": x = lx
            Case "centers": x = OnGrid(lx + (lw - w) / 2, 15)
            Case "rights": x = lx + lw - w
            Case "tops": y = ly
            Case "middles": y = OnGrid(ly + (lh - h) / 2, 15)
            Case "bottoms": y = ly + lh - h
            Case "grid": x = OnGrid(x, GridX): y = OnGrid(y, GridY)
            End Select
            PutPlace it, x, y, w, h
        End If
    Next
    Commit "Align"
End Sub

' What: width, height, both, grid.
Public Sub SameSize(ByVal What As String)
    Dim it As FormItem, x As Double, y As Double, w As Double, h As Double, lx As Double, ly As Double, lw As Double, lh As Double
    If mPicked.Count = 0 Then Exit Sub
    GetPlace Lead, lx, ly, lw, lh
    For Each it In mPicked
        If CanSize(it) And Not IsLine(it) Then
            GetPlace it, x, y, w, h
            If What = "width" Or What = "both" Then w = lw
            If (What = "height" Or What = "both") And Not HasOwnHeight(it) Then h = lh
            If What = "grid" Then
                w = OnGrid(w, GridX): If w = 0 Then w = GridX
                If Not HasOwnHeight(it) Then h = OnGrid(h, GridY): If h = 0 Then h = GridY
            End If
            PutPlace it, x, y, w, h
        End If
    Next
    Dock
    Commit "Same Size"
End Sub

' The gaps between the selected ones, from left to right (Upright: from top to bottom). What: equal, more, less, none.
Public Sub PutGaps(ByVal Upright As Boolean, ByVal What As String)
    Dim list() As FormItem, n As Long, it As FormItem, k As Long, x As Double, y As Double, w As Double, h As Double, at() As Double, size() As Double, gap As Double, step1 As Double
    Dim leadAt As Long, nextAt As Double
    n = mPicked.Count
    If n < 2 Or (What = "equal" And n < 3) Then Exit Sub
    ReDim list(0 To n): ReDim at(0 To n): ReDim size(0 To n)
    n = 0
    For Each it In mPicked
        GetPlace it, x, y, w, h
        If Upright Then x = y: w = h
        k = n
        Do While k > 0
            If at(k - 1) <= x Then Exit Do
            Set list(k) = list(k - 1): at(k) = at(k - 1): size(k) = size(k - 1)
            k = k - 1
        Loop
        Set list(k) = it: at(k) = x: size(k) = w
        n = n + 1
    Next
    If What = "equal" Then
        gap = at(n - 1) - at(0)
        For k = 0 To n - 2
            gap = gap - size(k)
        Next
        gap = gap / (n - 1)
        nextAt = at(0) + size(0) + gap
        For k = 1 To n - 2
            ShiftOne list(k), Upright, OnGrid(nextAt, 15) - at(k)
            nextAt = nextAt + size(k) + gap
        Next
    Else
        ' the leading one stays where it is
        For k = 0 To n - 1
            If list(k) Is Lead Then leadAt = k
        Next
        step1 = IIf(What = "none", 0, IIf(Upright, GridY, GridX) * IIf(What = "less", -1, 1))
        nextAt = at(leadAt) + size(leadAt)
        For k = leadAt + 1 To n - 1
            gap = step1: If What <> "none" Then gap = gap + at(k) - at(k - 1) - size(k - 1)
            ShiftOne list(k), Upright, nextAt + gap - at(k)
            nextAt = nextAt + gap + size(k)
        Next
        nextAt = at(leadAt)
        For k = leadAt - 1 To 0 Step -1
            gap = step1: If What <> "none" Then gap = gap + at(k + 1) - at(k) - size(k)
            nextAt = nextAt - gap - size(k)
            ShiftOne list(k), Upright, nextAt - at(k)
        Next
    End If
    Commit "Spacing"
End Sub

Private Sub ShiftOne(ByVal It As FormItem, ByVal Upright As Boolean, ByVal By As Double)
    Dim x As Double, y As Double, w As Double, h As Double
    If It.Num("Align", 0) <> 0 Then Exit Sub
    GetPlace It, x, y, w, h
    If Upright Then y = y + By Else x = x + By
    PutPlace It, x, y, w, h
End Sub

' All of them together into the middle of what they stand on.
Public Sub Center(ByVal Upright As Boolean)
    Dim it As FormItem, x As Double, y As Double, w As Double, h As Double, a As Double, b As Double, isFirst As Boolean, iw As Double, ih As Double
    If mPicked.Count = 0 Then Exit Sub
    isFirst = True
    For Each it In mPicked
        GetPlace it, x, y, w, h
        If Upright Then x = y: w = h
        If isFirst Or x < a Then a = x
        If isFirst Or x + w > b Then b = x + w
        isFirst = False
    Next
    InnerSize mPicked(1).Parent, iw, ih
    a = OnGrid((IIf(Upright, ih, iw) - (b - a)) / 2, 15) - a
    For Each it In mPicked
        ShiftOne it, Upright, a
    Next
    Commit "Center in Form"
End Sub

Public Sub PutOrder(ByVal ToFront As Boolean)
    Dim it As FormItem, k As Long, list As Collection, box As FormItem
    If mPicked.Count = 0 Then Exit Sub
    Set box = mPicked(1).Parent
    ' (among themselves they keep their order)
    Set list = New Collection
    For Each it In box.Kids
        If IsPicked(it) Then list.Add it
    Next
    If ToFront Then
        For k = list.Count To 1 Step -1
            Tree.Drop list(k): Tree.PutInFront list(k), box
        Next
    Else
        For k = 1 To list.Count
            Tree.Drop list(k): Tree.PutAtBack list(k), box
        Next
    End If
    Commit IIf(ToFront, "Bring to Front", "Send to Back")
End Sub

' ---------------------------------------------------------------- new controls, copies, deleting

' "" or why Box takes no control of this class.
Public Function MayStandOn(ByVal Class As String, ByVal Box As FormItem) As String
    Dim c As String
    c = LCase$(OwnClass(Class))
    If LCase$(Box.OwnClass1) = "mdiform" And c <> "picturebox" And c <> "data" And c <> "timer" And c <> "" Then
        MayStandOn = "Controls without the align property cannot be placed directly on the MDI form"
    End If
    ' (VB6 too: its OLE control works on forms only)
    If c = "ole" And LCase$(Tree.Root.OwnClass1) <> "form" Then MayStandOn = "The OLE control can stand on a form only"
End Function

' The size of a control that a double click puts on the form.
Public Sub FirstSize(ByVal Class As String, ByRef W As Double, ByRef H As Double)
    W = 1215: H = 495
    Select Case LCase$(OwnClass(Class))
    Case "combobox", "drivelistbox": H = 315
    Case "hscrollbar": H = 255
    Case "vscrollbar": W = 255: H = 1215
    Case "timer": W = 420: H = 420
    End Select
End Sub

' Class: VB.TextBox, Project1.Meter. The place in twips on Box; W and H may be negative for a Line, that begins at X, Y. The new control is selected.
Public Function AddControl(ByVal Class As String, ByVal Box As FormItem, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double) As FormItem
    Dim it As FormItem, c As String, n As String, k As Long
    c = OwnClass(Class)
    Set it = New FormItem
    it.Class = Class
    n = FreeName(it, Tree.All())
    it.Name = n
    k = ControlsByTab(False).Count
    Tree.PutInFront it, Box
    If LCase$(c) = "line" Then
        PutEnds it, X, Y, X + W, Y + H
    Else
        ' (VB6 gives a new control the font of what it stands on)
        If HasFont(it) Then CopyFont it, Box
        Select Case LCase$(c)
        Case "commandbutton", "checkbox", "optionbutton", "frame", "label", "data": PutRow it, "Caption", Quoted(n)
        Case "textbox", "combobox": PutRow it, "Text", Quoted(n)
        End Select
        If LCase$(c) = "data" Then
            PutRow it, "Connect", Quoted("Access"): PutRow it, "DatabaseName", Quoted(""): PutRow it, "DefaultCursorType", "0", "DefaultCursor"
            PutRow it, "DefaultType", "2", "UseJet": PutRow it, "Exclusive", "0", "False": PutRow it, "Options", "0": PutRow it, "ReadOnly", "0", "False"
            PutRow it, "RecordsetType", "1", "Dynaset": PutRow it, "RecordSource", Quoted("")
        End If
        If HasTab(c) Then PutRow it, "TabIndex", CStr(k)
        If c = "" Then PutRow it, "_ExtentX", "0": PutRow it, "_ExtentY", "0"
        PutPlace it, X, Y, W, H, True
        If LCase$(Box.OwnClass1) = "mdiform" And LCase$(c) <> "timer" Then PutRow it, "Align", "1", "Align Top": Dock
    End If
    Set mPicked = New Collection
    mPicked.Add it
    Set Newest = it
    Commit "New " & IIf(c = "", it.Class, c)
    Set Newest = Nothing
    RaiseEvent Picked
    Set AddControl = it
End Function

' What VB6 writes of a control that is not its own: the size in hundredths of a millimetre.
Private Sub PutExtent(ByVal It As FormItem)
    Dim x As Double, y As Double, w As Double, h As Double
    GetPlace It, x, y, w, h
    PutRow It, "_ExtentX", CStr(CLng(w * 2540 / 1440)): PutRow It, "_ExtentY", CStr(CLng(h * 2540 / 1440))
End Sub

Private Function HasFont(ByVal It As FormItem) As Boolean
    Dim info As PropInfo
    HasFont = FindProp(It.OwnClass1, "Font", info)
End Function

Private Sub CopyFont(ByVal It As FormItem, ByVal Box As FormItem)
    Dim k As Long
    For k = 0 To Box.Count - 1
        If Box.Key(k) = "font" Then It.PutRaw "Font", Box.Raw(k)
    Next
End Sub

Public Function Quoted(ByVal Text As String) As String
    Quoted = """" & Replace(Text, """", """""") & """"
End Function

' TabIndex counts from 0 without gaps.
Private Sub TidyTabs(ByVal List As Collection)
    Dim it As FormItem, k As Long
    For Each it In List
        If it.Num("TabIndex", -1) <> k Then PutRow it, "TabIndex", CStr(k)
        k = k + 1
    Next
End Sub

Public Sub Delete()
    Dim it As FormItem, box As FormItem
    If mPicked.Count = 0 Then Exit Sub
    Set box = mPicked(1).Parent
    For Each it In mPicked
        Tree.Drop it
    Next
    TidyTabs ControlsByTab(False)
    Set mPicked = New Collection
    If Not box Is Tree.Root Then mPicked.Add box
    Commit "Delete"
    RaiseEvent Picked
End Sub

' The selected controls as text, as they stand in the file.
Public Function CopyText() As String
    Dim c As FormItem
    If mPicked.Count = 0 Then Exit Function
    For Each c In mPicked(1).Parent.Kids
        If IsPicked(c) Then CopyText = CopyText & Tree.TextOf(c)
    Next
End Function

' Text came from CopyText, From are its pieces. It goes onto the box that is selected, or the one that the selected ones stand on, or the form. "" or
' what is wrong.
Public Function Paste(ByVal Text As String, ByVal From As FormBin) As String
    Dim t As FormTree, box As FormItem, it As FormItem, c As FormItem, k As Long, x As Double, y As Double, w As Double, h As Double, x0 As Double, y0 As Double
    Dim isFirst As Boolean, news As Collection
    Set t = New FormTree
    Paste = t.Take("Begin VB.Form Form1 " & vbCrLf & Indented(Text) & "End" & vbCrLf)
    If Paste <> "" Then Exit Function
    If t.Root.Kids.Count = 0 Then Paste = "there are no controls to paste": Exit Function
    Set box = Tree.Root
    If mPicked.Count > 0 Then
        Set box = Lead
        If Not IsBox(box.OwnClass1) Then Set box = box.Parent
    End If
    For Each it In t.Root.Kids
        Paste = MayStandOn(it.Class, box)
        If Paste <> "" Then Exit Function
    Next
    Set news = New Collection
    Set mPicked = New Collection
    ' the last one first, so that the one in front comes to the front
    For k = t.Root.Kids.Count To 1 Step -1
        Set it = t.Root.Kids(k).Copy()
        If Tree.LayerOf(it) < 2 Then
            Bring it, From
            For Each c In AllOf(it)
                NameCopy c, news
                If HasTab(c.OwnClass1) Then PutRow c, "TabIndex", CStr(100000 + news.Count)
                news.Add c
            Next
            Tree.PutInFront it, box
            mPicked.Add it
        End If
    Next
    ' to the upper left corner, in the places they had to each other
    isFirst = True
    For Each it In mPicked
        GetPlace it, x, y, w, h
        If isFirst Or x < x0 Then x0 = x
        If isFirst Or y < y0 Then y0 = y
        isFirst = False
    Next
    For Each it In mPicked
        GetPlace it, x, y, w, h
        PutPlace it, x - x0, y - y0, w, h
    Next
    TidyTabs ControlsByTab(False)
    Dock
    Commit "Paste"
    RaiseEvent Picked
End Function

Private Function Indented(ByVal Text As String) As String
    Dim w() As String, k As Long
    w = Split(Replace(Text, vbCrLf, vbLf), vbLf)
    For k = 0 To UBound(w)
        If w(k) <> "" Then w(k) = "   " & w(k)
    Next
    Indented = Join(w, vbCrLf)
    If Right$(Indented, 2) <> vbCrLf Then Indented = Indented & vbCrLf
End Function

Private Function AllOf(ByVal It As FormItem) As Collection
    Dim list As Collection
    Set list = New Collection
    AddAll list, It
    Set AllOf = list
End Function

Private Sub AddAll(ByVal List As Collection, ByVal It As FormItem)
    Dim c As FormItem
    List.Add It
    For Each c In It.Kids
        AddAll List, c
    Next
End Sub

' The pieces of a copy become pieces of this form; a line whose piece is lost goes too, unless it was cut out of this form just now: then it still names its piece.
Private Sub Bring(ByVal It As FormItem, ByVal From As FormBin)
    Dim c As FormItem, k As Long, v As String, f As String, at As Long, bytes As String, s As String
    For Each c In AllOf(It)
        For k = c.Count - 1 To 0 Step -1
            v = c.Value(c.Key(k))
            If Bin.IsRef(v, f, at) Then
                bytes = ""
                If Not From Is Nothing Then If Not From.Lacks(v) Then bytes = From.Piece(v)
                If bytes = "" Then
                    If Not From Is Bin Or Bin.IsNamed(mHead, v) Then c.PutRaw c.Key(k), ""
                Else
                    s = c.Raw(k)
                    c.PutRaw c.Key(k), Left$(s, InStr(s, "=")) & "   " & IIf(Left$(v, 1) = "$", "$", "") & Bin.Keep(bytes, BinName) & Tree.LineEnd
                End If
            End If
        Next
    Next
End Sub

' A name for a copied control: its own when it is free, else a control array or a new one. News: those that came before it.
Private Sub NameCopy(ByVal It As FormItem, ByVal News As Collection)
    Dim c As FormItem, same As FormItem, isGroup As Boolean, all As Collection
    Set all = Tree.All()
    For Each c In News
        all.Add c
    Next
    Set same = SameName(It.Name, Nothing, all, isGroup)
    If same Is Nothing Then Exit Sub
    If LCase$(same.Class) = LCase$(It.Class) Then If IntoArray(It, same, isGroup, all) Then Exit Sub
    PutRow It, "Index", ""
    It.Name = FreeName(It, all)
End Sub

' Another control called Name; IsGroup: it is one of a control array.
Private Function SameName(ByVal Name As String, ByVal But As FormItem, ByVal List As Collection, ByRef IsGroup As Boolean) As FormItem
    Dim c As FormItem
    For Each c In List
        If Not c Is But And LCase$(c.Name) = LCase$(Name) Then
            If SameName Is Nothing Then Set SameName = c
            If c.Has("Index") Then IsGroup = True
        End If
    Next
End Function

' It becomes the next one of the control array of Same, if the user wants one.
Private Function IntoArray(ByVal It As FormItem, ByVal Same As FormItem, ByVal IsGroup As Boolean, ByVal List As Collection) As Boolean
    Dim yes As Boolean, n As Long, c As FormItem, taken As String
    yes = IsGroup
    If Not IsGroup Then RaiseEvent Asking(Same.Name, yes)
    If Not yes Then Exit Function
    If Not IsGroup Then PutRow Same, "Index", "0"
    taken = "|"
    For Each c In List
        If Not c Is It And LCase$(c.Name) = LCase$(Same.Name) Then taken = taken & c.Value("Index") & "|"
    Next
    Do While InStr(taken, "|" & n & "|") > 0
        n = n + 1
    Loop
    It.Name = Same.Name
    PutRow It, "Index", CStr(n)
    IntoArray = True
End Function

' The first name for a new control that is free: Command1, Command2 ...
Private Function FreeName(ByVal It As FormItem, ByVal List As Collection) As String
    Dim c As FormItem, taken As String, n As Long, stem As String
    taken = "|"
    For Each c In List
        taken = taken & LCase$(c.Name) & "|"
    Next
    stem = IIf(It.OwnClass1 = "", Mid$(It.Class, InStrRev(It.Class, ".") + 1), NewName(It.OwnClass1))
    Do
        n = n + 1
    Loop While InStr(taken, "|" & LCase$(stem) & n & "|") > 0
    FreeName = stem & n
End Function

' ---------------------------------------------------------------- properties

' The value of a property for the Properties window.
Public Function Shown(ByVal It As FormItem, ByVal Name As String) As String
    Dim info As PropInfo, v As String
    If Name = "(Name)" Then Shown = It.Name: Exit Function
    v = It.Value(Name)
    If Not FindProp(BookName(It), Name, info) Then Shown = Plain(v): Exit Function
    If info.IsOwn Then Shown = OwnShown(It, info, v): Exit Function
    If It Is Tree.Root Then v = RootValue(Name, v)
    If v = "" Then v = info.Default
    Select Case info.Kind
    Case PK_FONT
        Shown = Plain(It.Part("Font", "Name"))
        If Shown = "" Then Shown = "MS Sans Serif"
    Case PK_PICTURE: Shown = PictureName(v)
    Case PK_ITEMS, PK_DATA: Shown = "(List)"
    Case PK_PAGES
        Shown = Replace(Bin.PagesIn(v), "|", ", ")
        If Shown = "" Then Shown = "(None)"
    Case PK_FORMAT: Shown = IIf(It.Part("DataFormat", "Type") = "", "", "(Custom)")
    Case PK_FLAG: Shown = IIf(Val(v) = 0, "False", "True")
    Case PK_CHOICE: Shown = CLng(Val(v)) & " - " & ValueName(info.Values, Val(v))
    Case PK_SIZE, PK_NUMBER: Shown = CStr(Val(v))
    Case PK_KEYS: Shown = KeysShown(v)
    Case PK_INDEX, PK_COLOR: Shown = v
    Case Else: Shown = Plain(v)
    End Select
End Function

' The lines of List or ItemData, with vbCrLf between them; the text of a property without a cut.
Public Function LinesOf(ByVal It As FormItem, ByVal Name As String) As String
    If LCase$(Name) = "text" Then LinesOf = Plain(It.Value(Name)) Else LinesOf = Replace(Bin.ListIn(It.Value(Name)), vbLf, vbCrLf)
End Function

Private Function Plain(ByVal Value As String) As String
    Dim f As String, at As Long
    If Bin.IsRef(Value, f, at) Then
        Plain = Bin.TextIn(Value)
    ElseIf Left$(Value, 1) = """" And Len(Value) > 1 Then
        Plain = Replace(Mid$(Value, 2, Len(Value) - 2), """""", """")
    Else
        Plain = Value
    End If
End Function

Private Function PictureName(ByVal Value As String) As String
    Dim s As String, four As String
    PictureName = "(None)"
    If Value = "" Then Exit Function
    s = Bin.PictureIn(Value)
    If s = "" Then Exit Function
    four = Hex$(AscW(s)) & "," & Hex$(AscW(Mid$(s & "  ", 2))) & "," & Hex$(AscW(Mid$(s & "   ", 3)))
    Select Case four
    Case "0,0,1", "0,0,2": PictureName = "(Icon)"
    Case "D7,CD,C6", "1,0,9", "1,0,0": PictureName = "(Metafile)"
    Case Else: PictureName = "(Bitmap)"
    End Select
End Function

Private Function FrameKind() As Long
    Dim c As String
    c = LCase$(Tree.Root.OwnClass1)
    If c = "form" Then FrameKind = Tree.Root.Num("BorderStyle", 2) Else If c = "mdiform" Then FrameKind = 2
    If FrameKind < 0 Or FrameKind > 5 Then FrameKind = 2
End Function

' The outside of the window follows from its inside, that the file has.
Private Function RootValue(ByVal Name As String, ByVal Value As String) As String
    Dim w As Double, h As Double, k As Long
    RootValue = Value
    InnerSize Tree.Root, w, h
    k = FrameKind()
    Select Case LCase$(Name)
    Case "width": RootValue = SizeText(w + mFrameW(k))
    Case "height": RootValue = SizeText(h + mFrameH(k))
    Case "left": RootValue = SizeText(Tree.Root.Num("ClientLeft", 0) - mFrameX(k))
    Case "top": RootValue = SizeText(Tree.Root.Num("ClientTop", 0) - mFrameY(k))
    End Select
End Function

' Sets the property of all that is selected (of the form when nothing is). "" or what is wrong with Text; then nothing has changed. Key: changes with the
' same one after each other are one step for Undo (a caption while it is typed).
Public Function SetProp(ByVal Name As String, ByVal Text As String, Optional ByVal Key As String) As String
    Dim it As FormItem
    For Each it In Targets()
        SetProp = SetOne(it, Name, Text)
        If SetProp <> "" Then GiveUp: Exit Function
    Next
    Commit IIf(Name = "(Name)", "Name", Name), Key
End Function

Private Function Targets() As Collection
    Dim it As FormItem, list As Collection
    Set list = New Collection
    If mPicked.Count = 0 Then list.Add Tree.Root
    For Each it In mPicked
        list.Add it
    Next
    Set Targets = list
End Function

Private Function SetOne(ByVal It As FormItem, ByVal Name As String, ByVal Text As String) As String
    Dim info As PropInfo, v As String, note As String, k As Long, d As Double, places As Collection, own As String, key1 As String
    If Name = "(Name)" Then SetOne = PutName(It, Text): Exit Function
    own = LCase$(It.OwnClass1)
    key1 = LCase$(Name)
    If Not FindProp(BookName(It), Name, info) Then SetOne = SetForeign(It, Name, Text): Exit Function
    If info.IsOwn Then SetOne = SetOwn(It, info, Text): Exit Function
    Select Case info.Kind
    Case PK_TEXT, PK_SOURCE
        If key1 = "passwordchar" And Len(Text) > 1 Then SetOne = BAD_VALUE: Exit Function
        v = TextValue(Text)
    Case PK_LINES
        If It.Num("MultiLine", 0) <> 0 And Text <> "" Then v = Bin.Keep(Bin.PackText(Text), BinName) Else v = TextValue(Text)
    Case PK_NUMBER
        If Not ReadNumber(Text, d) Then SetOne = BAD_VALUE: Exit Function
        If d <> Fix(d) Or Abs(d) > 2147483647# Or Not InRange(key1, d) Then SetOne = BAD_VALUE: Exit Function
        If key1 = "tabindex" Then MoveTab It, d: Exit Function
        v = CStr(CLng(d))
    Case PK_SIZE
        If Not ReadNumber(Text, d) Then SetOne = BAD_VALUE Else SetOne = SetPlace(It, key1, d)
        Exit Function
    Case PK_FLAG
        If Not ReadFlag(Text, k) Then SetOne = BAD_VALUE: Exit Function
        v = CStr(k): note = IIf(k = 0, "False", "True")
    Case PK_COLOR
        If Not ReadColor(Text, v) Then SetOne = BAD_VALUE: Exit Function
        If It.Num("Appearance", 1) = 0 Then info.Always = True
    Case PK_CHOICE
        If Not ReadChoice(Text, info.Values, k) Then SetOne = BAD_VALUE: Exit Function
        v = CStr(k): note = ValueName(info.Values, k)
    Case PK_INDEX
        SetOne = SetIndex(It, Text)
        Exit Function
    Case PK_ITEMS
        PutItems It, Text
        Exit Function
    Case PK_DATA
        If It.Has("List") Then PutData It, Text
        Exit Function
    Case PK_KEYS
        v = KeysFile(Text)
        If v = "" And Text <> "" And Text <> "(None)" Then SetOne = BAD_VALUE: Exit Function
    Case Else
        SetOne = BAD_VALUE: Exit Function
    End Select
    If own = "menu" Then SetOne = MenuProblem(It, key1, v): If SetOne <> "" Then Exit Function
    If own = "listbox" Then
        If (key1 = "style" And v = "1" And It.Num("MultiSelect", 0) <> 0) Or (key1 = "multiselect" And v <> "0" And It.Num("Style", 0) = 1) Then
            SetOne = "MultiSelect must be 0 - None when Style is 1 - Checkbox"
            Exit Function
        End If
    End If
    If key1 = "scalemode" Then Set places = PlacesOn(It)
    PutRow It, info.Name, IIf(v = info.Default And Not info.Always, "", v), note
    SetOne = Follow(It, own, key1, v, places)
End Function

' What else changes with the property.
Private Function Follow(ByVal It As FormItem, ByVal Own As String, ByVal Name As String, ByVal Value As String, ByVal Places As Collection) As String
    Dim c As FormItem, w As Double, h As Double, info As PropInfo, isPlain As Boolean
    Select Case Name
    Case "scalemode"
        If Value = "0" Then
            InnerSize It, w, h
            If Not It.Has("ScaleWidth") Then PutRow It, "ScaleWidth", SizeText(w): PutRow It, "ScaleHeight", SizeText(h)
        Else
            PutRow It, "ScaleLeft", "": PutRow It, "ScaleTop", ""
            InnerChanged It
        End If
        PutPlacesOn It, Places
    Case "appearance"
        ' (VB6: a flat control or form gets the colours of paper)
        If Own <> "commandbutton" Then If FindProp(Own, "BackColor", info) Then isPlain = (info.Default = "&H8000000F&")
        If isPlain And Value = "0" Then
            PutRow It, "BackColor", "&H80000005&": PutRow It, "ForeColor", "&H80000008&"
        ElseIf isPlain Then
            If It.Value("BackColor") = "&H80000005&" Then PutRow It, "BackColor", ""
            If It.Value("ForeColor") = "&H80000008&" Then PutRow It, "ForeColor", ""
        End If
        InnerChanged It
    Case "borderstyle"
        If Own = "form" Then
            ' (VB6 takes the buttons from a frame that cannot be sized, and the place on the taskbar from a dialog or a tool window)
            isPlain = (Value = "2" Or Value = "0")
            PutRow It, "MaxButton", IIf(isPlain, "", "0"), "False": PutRow It, "MinButton", IIf(isPlain, "", "0"), "False"
            PutRow It, "ShowInTaskbar", IIf(Val(Value) > 2, "0", ""), "False"
        End If
        InnerChanged It
    Case "default", "cancel"
        If Value = "-1" Then
            For Each c In Tree.All()
                If Not c Is It Then If c.Num(Name, 0) <> 0 Then PutRow c, Name, ""
            Next
        End If
    Case "value"
        If Own = "optionbutton" And Value = "-1" Then
            For Each c In It.Parent.Kids
                If Not c Is It And LCase$(c.OwnClass1) = "optionbutton" Then PutRow c, "Value", ""
            Next
        End If
    Case "multiline"
        If It.Has("Text") Then Follow = SetOne(It, "Text", Plain(It.Value("Text")))
    Case "align"
        Dock
    End Select
End Function

' The property pages of a UserControl in their order, with | between the names.
Public Property Get Pages() As String
    Pages = Bin.PagesIn(Tree.Root.Value("PropertyPages"))
End Property

Public Sub PutPages(ByVal Names As String)
    If Names = Pages Then Exit Sub
    PutRow Tree.Root, "PropertyPages", IIf(Names = "", "", Bin.Keep(Bin.PackPages(Names), BinName))
    Commit "PropertyPages"
End Sub

' ---------------------------------------------------------------- menus

' A menu that stands in the form gets a value: what VB6 does not let through.
Private Function MenuProblem(ByVal It As FormItem, ByVal Name As String, ByVal Value As String) As String
    Dim c As FormItem, isTop As Boolean, isBar As Boolean
    If It.Parent Is Nothing Then Exit Function          ' (a line of the menu editor, which looks at all of them itself)
    isTop = (It.Parent Is Tree.Root)
    If Name = "caption" Then
        If Value = """-""" And (isTop Or It.Kids.Count > 0) Then MenuProblem = "Cannot use separator bar as menu name for this control"
        Exit Function
    End If
    isBar = (Shown(It, "Caption") = "-")
    Select Case Name
    Case "shortcut"
        If Value = "" Then Exit Function
        If isTop Then MenuProblem = "Can't assign shortcut key to a top level menu": Exit Function
        If isBar Then MenuProblem = "Separator may not be checked or disabled, or have a shortcut key": Exit Function
        For Each c In Tree.All()
            If Not c Is It And KeysShown(c.Value("Shortcut")) = KeysShown(Value) Then MenuProblem = "Shortcut key already assigned": Exit Function
        Next
    Case "checked"
        If Value <> "0" And (isTop Or It.Kids.Count > 0) Then MenuProblem = "Can't put check mark here": Exit Function
        If Value <> "0" And isBar Then MenuProblem = "Separator may not be checked or disabled, or have a shortcut key"
    Case "enabled"
        If Value = "0" And isBar Then MenuProblem = "Separator may not be checked or disabled, or have a shortcut key"
    Case "windowlist"
        If Value = "0" Then Exit Function
        If isBar Then MenuProblem = "Separator may not be the Window List menu": Exit Function
        For Each c In Tree.All()
            If Not c Is It And c.Num("WindowList", 0) <> 0 Then MenuProblem = "Can't have more than one Window List menu": Exit Function
        Next
    Case "negotiateposition"
        If Value <> "0" And Not isTop Then MenuProblem = "Only Top Level Menus can have non-zero NegotiatePosition"
    Case "visible"
        If Value <> "0" Or isTop Then Exit Function
        For Each c In It.Parent.Kids
            If Not c Is It And c.Num("Visible", -1) <> 0 Then Exit Function
        Next
        MenuProblem = "At least one submenu item must be visible"
    End Select
End Function

' For the menu editor: a value of a line that does not stand in the form yet.
Public Function PutMenuValue(ByVal It As FormItem, ByVal Name As String, ByVal Text As String) As String
    Dim d As Double
    If Name = "Index" Then
        Text = Trim$(Text)
        If Text <> "" Then
            If Not ReadNumber(Text, d) Then PutMenuValue = BAD_VALUE: Exit Function
            If d <> Fix(d) Or d < 0 Or d > 32767 Then PutMenuValue = "Invalid control array index": Exit Function
            Text = CStr(CLng(d))
        End If
        PutRow It, "Index", Text
    Else
        PutMenuValue = SetOne(It, Name, Text)
    End If
End Function

' Why a menu cannot have the name: it is none, or something else on the form has it.
Public Function NameProblem(ByVal Name As String) As String
    Dim c As FormItem
    If Not IsLegalName(Name) Then NameProblem = "Not a legal object name: '" & Name & "'": Exit Function
    For Each c In Tree.All()
        If Tree.LayerOf(c) < 2 And LCase$(c.Name) = LCase$(Name) Then
            If c Is Tree.Root Then NameProblem = "Name '" & Name & "' conflicts with existing module, project, or object library" Else NameProblem = "'" & Name & "' is a control name"
            Exit Function
        End If
    Next
End Function

' The menus of the form are these now: List has them line by line, the Tag of each says how deep it stands.
Public Sub PutMenus(ByVal List As Collection)
    Dim k As Long, it As FormItem, above(0 To 20) As FormItem
    For k = Tree.Root.Kids.Count To 1 Step -1
        If Tree.LayerOf(Tree.Root.Kids(k)) = 2 Then Tree.Root.Kids.Remove k
    Next
    Set above(0) = Tree.Root
    For Each it In List
        Set it.Parent = above(it.Tag)
        above(it.Tag).Kids.Add it
        Set above(it.Tag + 1) = it
        it.Tag = 0
    Next
    Set mPicked = New Collection
    Commit "Menus"
    RaiseEvent Picked
End Sub

' ---------------------------------------------------------------- what only the control knows

' The font that a live control has told; Nothing: it has not.
Public Function OwnFont(ByVal It As FormItem, ByVal Name As String) As StdFont
    If It.Live Is Nothing Then Exit Function
    On Error Resume Next
    Set OwnFont = It.Live.ReadProperty("p:" & Name)
End Function

' The value of a property that the live control told, else what the file has.
Private Function OwnShown(ByVal It As FormItem, ByRef Info As PropInfo, ByVal Written As String) As String
    Dim f As StdFont, p As StdPicture, v As Variant, isIt As Boolean
    If Not It.Live Is Nothing Then
        On Error Resume Next
        Select Case Info.Kind
        Case PK_FONT: Set f = It.Live.ReadProperty("p:" & Info.Name): isIt = Not f Is Nothing
        Case PK_PICTURE: Set p = It.Live.ReadProperty("p:" & Info.Name): isIt = Not p Is Nothing
        Case Else: v = It.Live.ReadProperty("p:" & Info.Name): isIt = Not IsEmpty(v)
        End Select
        On Error GoTo 0
    End If
    Select Case Info.Kind
    Case PK_FONT: If isIt Then OwnShown = f.Name Else OwnShown = Plain(It.Part(Info.Name, "Name"))
    Case PK_PICTURE
        If isIt Then OwnShown = Choose(IIf(p.Type < 0 Or p.Type > 4, 0, p.Type) + 1, "(None)", "(Bitmap)", "(Metafile)", "(Icon)", "(Metafile)") Else OwnShown = PictureName(Written)
    Case Else
        If Not isIt Then
            If Written = "" Then Exit Function
            v = Plain(Written)
            If Info.Kind = PK_COLOR Then v = Val(v)
        End If
        If IsNull(v) Then Exit Function
        Select Case Info.Kind
        Case PK_FLAG: OwnShown = IIf(Val(CDbl(v)) = 0, "False", "True")
        Case PK_CHOICE: OwnShown = ValueName(Info.Values, CLng(v)): OwnShown = CLng(v) & IIf(OwnShown = "", "", " - " & OwnShown)
        Case PK_COLOR: OwnShown = "&H" & Right$("0000000" & Hex$(CLng(v)), 8) & "&"
        Case Else: OwnShown = CStr(v)
        End Select
    End Select
End Function

Private Function SetOwn(ByVal It As FormItem, ByRef Info As PropInfo, ByVal Text As String) As String
    Dim d As Double, k As Long, s As String, v As Variant
    SetOwn = BAD_VALUE
    Select Case Info.Kind
    Case PK_FLAG
        If Not ReadFlag(Text, k) Then Exit Function
        v = (k <> 0)
    Case PK_CHOICE
        If Not ReadChoice(Text, Info.Values, k) Then Exit Function
        v = k
    Case PK_COLOR
        If Not ReadColor(Text, s) Then Exit Function
        v = CLng(Val(s))
    Case PK_NUMBER, PK_SIZE
        If Not ReadNumber(Text, d) Then Exit Function
        v = d
    Case PK_TEXT, PK_LINES: v = Text
    Case Else: Exit Function
    End Select
    SetOwn = PutOwnValue(It, Info.Name, v)
End Function

' "" or what the control says. A control that does not live gets only its line.
Private Function PutOwnValue(ByVal It As FormItem, ByVal Name As String, ByVal Value As Variant) As String
    Dim taken As Boolean, s As String
    RaiseEvent OwnSet(It, Name, Value, taken, PutOwnValue)
    If PutOwnValue <> "" Then Exit Function
    ' (WriteOwn leaves the name of a lost piece as it is: here the user gives it another value)
    If taken And Not HasBlocks(It) And Not Bin.Lacks(It.Value(Name)) Then Exit Function
    It.PutRaw Name, OwnLines(It, Name, Value)
    If Not taken Then Set It.Live = Nothing
End Function

' The line, or the block, that says Name = Value as VB6 writes it for a PropertyBag; "": there is nothing to write.
Private Function OwnLines(ByVal It As FormItem, ByVal Name As String, ByVal Value As Variant) As String
    Dim s As String, b() As Byte, k As Long, note As String
    If IsObject(Value) Then
        If Value Is Nothing Then Exit Function
        If TypeOf Value Is StdFont Then OwnLines = FontLines(It, Name, Value): Exit Function
        If TypeOf Value Is StdPicture Then
            s = BytesOfPicture(Value)
            If s <> "" Then OwnLines = It.FileLine(Name, Bin.Keep(Bin.PackPicture(s), BinName), "") & Tree.LineEnd
        End If
        Exit Function
    End If
    Select Case VarType(Value)
    Case vbEmpty, vbNull: Exit Function
    Case vbBoolean: s = IIf(Value, "-1", "0"): note = IIf(Value, "True", "False")
    Case vbString: s = TextValue(Value)
    Case vbArray + vbByte
        b = Value
        s = String$(UBound(b) + 1, 32)
        For k = 0 To UBound(b): Mid$(s, k + 1, 1) = ChrW$(b(k)): Next
        s = Bin.Keep(Bin.PackBytes(s), BinName)
    Case Else
        s = Trim$(Str$(CDbl(Value)))
        If Left$(s, 1) = "." Then s = "0" & s
        If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    End Select
    OwnLines = It.FileLine(Name, s, note) & Tree.LineEnd
End Function

' What the live control wrote of itself (WriteProperties) takes the place of the lines that were its own. It has never seen a piece that is lost: the line that names
' it stays, unless the control has another value now than before.
Public Sub WriteOwn(ByVal It As FormItem, ByVal Answer As PropertyBag)
    Dim k As Long, n As Variant, s As String, lines As Collection, names As Collection, before As PropertyBag, was As String, isOther As Boolean
    Set before = It.Live
    Set It.Live = Answer
    If HasBlocks(It) Then Exit Sub
    Set lines = New Collection: Set names = New Collection
    For Each n In Split(Answer.ReadProperty("names", ""), "|")
        s = OwnLines(It, n, LiveValue(Answer, "o:" & n)(0))
        isOther = (s <> "")
        If isOther And Bin.Lacks(It.Value(n)) Then
            was = s
            If Not before Is Nothing Then was = OwnLines(It, n, LiveValue(before, "o:" & n)(0))
            isOther = (was <> s)
            If isOther Then It.PutRaw n, ""
        End If
        If isOther Then lines.Add s: names.Add n
    Next
    For k = It.Count - 1 To 0 Step -1
        If It.IsOwnLine(k) Then If Not Bin.Lacks(It.Value(It.Key(k))) Then It.PutRaw It.Key(k), ""
    Next
    For k = 1 To lines.Count: It.AddRaw names(k), lines(k): Next
End Sub

Private Function LiveValue(ByVal From As PropertyBag, ByVal Name As String) As Variant
    LiveValue = Array(From.ReadProperty(Name, Empty))
End Function

' It has properties that are objects with lines of their own, other than fonts: these stay as they are in the file.
Public Function HasBlocks(ByVal It As FormItem) As Boolean
    Dim k As Long, s As String
    For k = 0 To It.Count - 1
        If It.IsOwnLine(k) Then
            s = It.Raw(k)
            If LCase$(Left$(s, 14)) = "beginproperty " Then If InStr(1, Left$(s, InStr(s, vbLf)), "{0BE35203-8F91-11CE-9DE3-00AA004BB851}", vbTextCompare) = 0 Then HasBlocks = True: Exit Function
        End If
    Next
End Function

' A control that was just put on the form has made itself: its lines, and the size that it chose (0: none). Part of the last step.
Public Sub TakeBorn(ByVal It As FormItem, ByVal Answer As PropertyBag, ByVal W As Double, ByVal H As Double)
    Dim x As Double, y As Double, cw As Double, ch As Double
    WriteOwn It, Answer
    If W > 0 Then GetPlace It, x, y, cw, ch: If Abs(cw - W) >= 1 Or Abs(ch - H) >= 1 Then PutPlace It, x, y, W, H
    If Tree.Text() = mHead Then Exit Sub
    mHead = Tree.Text()
    RaiseEvent Fitted
End Sub

' The property pages of a control were used, and WriteOwn has put what it says: a step.
Public Sub CommitPages()
    Commit "Property Pages"
End Sub

' The values of the own lines of It, for the live control: "v:name" each, and "names".
Public Sub ReadOwn(ByVal It As FormItem, ByVal Into As PropertyBag)
    Dim k As Long, nm As String, v As String, names As String, f As StdFont, b() As Byte, i As Long, p As StdPicture, isBlock As Boolean
    For k = 0 To It.Count - 1
        If It.IsOwnLine(k) Then
            nm = It.Key(k)
            v = It.Value(nm)
            isBlock = (LCase$(Left$(It.Raw(k), 14)) = "beginproperty ")
            If isBlock Then
                If It.Part(nm, "Name") <> "" And It.Part(nm, "Weight") <> "" Then
                    Set f = New StdFont
                    f.Name = Plain(It.Part(nm, "Name")): f.Size = Val(It.Part(nm, "Size")): f.Charset = Val(It.Part(nm, "Charset")): f.Weight = Val(It.Part(nm, "Weight"))
                    f.Underline = Val(It.Part(nm, "Underline")) <> 0: f.Italic = Val(It.Part(nm, "Italic")) <> 0: f.Strikethrough = Val(It.Part(nm, "Strikethrough")) <> 0
                    Into.WriteProperty "v:" & nm, f
                    names = names & "|" & nm
                End If
            ElseIf v <> "" Then
                names = names & "|" & nm
                If Bin.PictureIn(v) <> "" Then
                    Set p = PictureFrom(Bin.PictureIn(v))
                    Into.WriteProperty "v:" & nm, p
                ElseIf Left$(v, 1) = """" And InStr(v, """:") > 0 And Bin.Piece(v) <> "" Then
                    v = Mid$(Bin.Piece(v), 5)
                    ReDim b(0 To IIf(Len(v) = 0, 0, Len(v) - 1))
                    For i = 1 To Len(v): b(i - 1) = AscW(Mid$(v, i, 1)): Next
                    Into.WriteProperty "v:" & nm, b
                ElseIf Left$(v, 1) = """" Or Left$(v, 1) = "$" Then
                    Into.WriteProperty "v:" & nm, Plain(v)
                ElseIf Left$(v, 2) = "&H" Then
                    Into.WriteProperty "v:" & nm, CLng(v)
                ElseIf Left$(v, 1) = "#" Then
                    Into.WriteProperty "v:" & nm, CDate(Mid$(v, 2, Len(v) - 2))
                ElseIf InStr(v, ".") = 0 And InStr(1, v, "E", vbTextCompare) = 0 And Abs(Val(v)) < 2147483648# Then
                    Into.WriteProperty "v:" & nm, CLng(Val(v))
                Else
                    Into.WriteProperty "v:" & nm, Val(v)
                End If
            End If
        End If
    Next
    Into.WriteProperty "names", Mid$(names, 2)
End Sub

' ---------------------------------------------------------------- what only the file knows

' A property of a library's control that only the file knows.
Private Function SetForeign(ByVal It As FormItem, ByVal Name As String, ByVal Text As String) As String
    Dim was As String, d As Double
    was = It.Value(Name)
    If was = "" Then SetForeign = BAD_VALUE: Exit Function
    If Left$(was, 1) = """" Or Left$(was, 2) = "$""" Then PutRow It, Name, TextValue(Text): Exit Function
    If Not ReadNumber(Text, d) Then SetForeign = BAD_VALUE: Exit Function
    PutRow It, Name, SizeText(d)
End Function

' A text in quotes; a long one, or one with a line end in it, goes beside the form.
Private Function TextValue(ByVal Text As String) As String
    Dim k As Long, c As Long, isFar As Boolean
    isFar = Len(Text) >= 128
    For k = 1 To Len(Text)
        c = AscW(Mid$(Text, k, 1))
        If c >= 0 And c < 32 And c <> 9 Then isFar = True: Exit For
    Next
    If isFar Then TextValue = "$" & Bin.Keep(Bin.PackLong(Text), BinName) Else TextValue = Quoted(Text)
End Function

Private Function ReadNumber(ByVal Text As String, ByRef Number As Double) As Boolean
    Text = Trim$(Text)
    On Error GoTo NoNumber
    If UCase$(Left$(Text, 2)) = "&H" Then
        Number = CLng(Text): ReadNumber = True
    ElseIf IsNumeric(Text) Then
        Number = CDbl(Text): ReadNumber = True
    End If
NoNumber:
End Function

Private Function ReadFlag(ByVal Text As String, ByRef Flag As Long) As Boolean
    Dim d As Double
    Text = LCase$(Trim$(Text))
    If Text = "" Then Exit Function
    ReadFlag = True
    If Text = Left$("true", Len(Text)) Or Text = "yes" Or Text = "on" Then
        Flag = -1
    ElseIf Text = Left$("false", Len(Text)) Or Text = "no" Or Text = "off" Then
        Flag = 0
    ElseIf ReadNumber(Text, d) Then
        Flag = IIf(d = 0, 0, -1)
    Else
        ReadFlag = False
    End If
End Function

' Value: as the file has it, &H00C0C0C0&.
Public Function ReadColor(ByVal Text As String, ByRef Value As String) As Boolean
    Dim s As String, k As Long, d As Double
    s = UCase$(Trim$(Text))
    If Left$(s, 2) = "&H" Then
        s = Mid$(s, 3)
        If Right$(s, 1) = "&" Then s = Left$(s, Len(s) - 1)
        If s = "" Or Len(s) > 8 Then Exit Function
        For k = 1 To Len(s)
            If InStr("0123456789ABCDEF", Mid$(s, k, 1)) = 0 Then Exit Function
        Next
    Else
        If Not ReadNumber(s, d) Then Exit Function
        If d < -2147483648# Or d > 2147483647# Or d <> Fix(d) Then Exit Function
        s = Hex$(CLng(d))
    End If
    s = String$(8 - Len(s), "0") & s
    Select Case Left$(s, 2)
    Case "00", "01", "02"
    Case "80": If Left$(s, 6) <> "800000" Or CLng("&H" & Right$(s, 2)) > 24 Then Exit Function
    Case Else: Exit Function
    End Select
    Value = "&H" & s & "&"
    ReadColor = True
End Function

Private Function ReadChoice(ByVal Text As String, ByVal Values As String, ByRef Number As Long) As Boolean
    Dim w() As String, k As Long, d As Double, p As Long, isNumber As Boolean
    w = Split(Values, "|")
    Text = LCase$(Trim$(Text))
    If Text = "" Then Exit Function
    isNumber = ReadNumber(Text, d)
    For k = 0 To UBound(w)
        p = InStr(w(k), " - ")
        If LCase$(w(k)) = Text Or LCase$(Mid$(w(k), p + 3)) = Text Or (isNumber And Val(w(k)) = d) Then Number = Val(w(k)): ReadChoice = True: Exit Function
    Next
End Function

Private Function InRange(ByVal Name As String, ByVal Number As Double) As Boolean
    InRange = True
    Select Case Name
    Case "interval": InRange = (Number >= 0 And Number <= 65535)
    Case "largechange", "smallchange", "drawwidth", "borderwidth": InRange = (Number >= 1 And Number <= 32767)
    Case "max", "min", "value": InRange = (Number >= -32768 And Number <= 32767)
    Case "maxlength", "columns", "tabindex": InRange = (Number >= 0)
    Case "linktimeout": InRange = (Number >= -1 And Number <= 65535)
    End Select
End Function

' TabIndex: the others make room.
Private Sub MoveTab(ByVal It As FormItem, ByVal NewIndex As Double)
    Dim list As Collection, k As Long
    If Not HasTab(It.OwnClass1) Then Exit Sub
    Set list = ControlsByTab(False)
    For k = 1 To list.Count
        If list(k) Is It Then list.Remove k: Exit For
    Next
    If NewIndex >= list.Count Then list.Add It Else list.Add It, , NewIndex + 1
    TidyTabs list
End Sub

' The controls get the numbers of the Tab key in the order of List.
Public Sub PutTabOrder(ByVal List As Collection)
    TidyTabs List
    Commit "Tab Order"
End Sub

Private Function SetPlace(ByVal It As FormItem, ByVal Name As String, ByVal Number As Double) As String
    Dim ux As Double, uy As Double, ox As Double, oy As Double, x As Double, y As Double, w As Double, h As Double, k As Long, places As Collection
    If (Name = "width" Or Name = "height" Or Name = "clientwidth" Or Name = "clientheight") And Number < 0 Then SetPlace = BAD_VALUE: Exit Function
    If Left$(Name, 5) = "scale" Then
        If (Name = "scalewidth" Or Name = "scaleheight") And Number = 0 Then SetPlace = BAD_VALUE: Exit Function
        ' units of the user's own: the controls stay where they are and get other numbers
        Set places = PlacesOn(It)
        InnerSize It, w, h
        UnitsOf It, ux, uy, ox, oy
        If It.Num("ScaleMode", 1) <> 0 Then PutRow It, "ScaleWidth", SizeText(w / ux): PutRow It, "ScaleHeight", SizeText(h / uy)
        PutRow It, "ScaleMode", "0", "User"
        Select Case Name
        Case "scaleleft": PutRow It, "ScaleLeft", IIf(Number = 0, "", SizeText(Number))
        Case "scaletop": PutRow It, "ScaleTop", IIf(Number = 0, "", SizeText(Number))
        Case "scalewidth": PutRow It, "ScaleWidth", SizeText(Number)
        Case "scaleheight": PutRow It, "ScaleHeight", SizeText(Number)
        End Select
        PutPlacesOn It, places
        Exit Function
    End If
    If It Is Tree.Root Then
        k = FrameKind()
        InnerSize It, w, h
        Select Case Name
        Case "width": FormSize Number - mFrameW(k), h
        Case "height": FormSize w, Number - mFrameH(k)
        Case "left": PutRow It, "ClientLeft", SizeText(Number + mFrameX(k))
        Case "top": PutRow It, "ClientTop", SizeText(Number + mFrameY(k))
        Case "clientwidth": FormSize Number, h
        Case "clientheight": FormSize w, Number
        Case "hscrollsmallchange": PutRow It, "HScrollSmallChange", SizeText(Number)
        Case "vscrollsmallchange": PutRow It, "VScrollSmallChange", SizeText(Number)
        End Select
        Dock
        Exit Function
    End If
    UnitsOf It.Parent, ux, uy, ox, oy
    GetPlace It, x, y, w, h
    Select Case Name
    Case "x1", "x2", "y1", "y2": PutRow It, UCase$(Name), SizeText(Number): Exit Function
    Case "left": PutPlace It, (Number - ox) * ux, y, w, h: PutRow It, "Left", SizeText(Number)
    Case "top": PutPlace It, x, (Number - oy) * uy, w, h: PutRow It, "Top", SizeText(Number)
    Case "width": PutPlace It, x, y, Number * Abs(ux), h: PutRow It, "Width", SizeText(Number)
    Case "height"
        If HasOwnHeight(It) Then SetPlace = "'Height' property is read-only": Exit Function
        PutPlace It, x, y, w, Number * Abs(uy): PutRow It, "Height", SizeText(Number)
    End Select
    Dock
End Function

Public Function IsLegalName(ByVal Name As String) As Boolean
    Dim k As Long, c As String, isLetter As Boolean
    If Name = "" Or Len(Name) > 40 Then Exit Function
    For k = 1 To Len(Name)
        c = LCase$(Mid$(Name, k, 1))
        isLetter = (c >= "a" And c <= "z") Or AscW(c) > 127 Or AscW(c) < 0
        If Not isLetter Then If k = 1 Or Not ((c >= "0" And c <= "9") Or c = "_") Then Exit Function
    Next
    IsLegalName = True
End Function

Private Function PutName(ByVal It As FormItem, ByVal NewName1 As String) As String
    Dim same As FormItem, isGroup As Boolean, all As Collection
    If NewName1 = It.Name Then Exit Function
    If Not IsLegalName(NewName1) Then PutName = "Not a legal object name: '" & NewName1 & "'": Exit Function
    Set all = Tree.All()
    If LCase$(NewName1) <> LCase$(It.Name) Then Set same = SameName(NewName1, It, all, isGroup) Else Respelled = NewName1
    If It Is Tree.Root Then
        If Not same Is Nothing Then PutName = "'" & NewName1 & "' is a control name": Exit Function
        Tree.PutName It.Name, NewName1
    ElseIf Not same Is Nothing Then
        If same Is Tree.Root Then PutName = "Name '" & NewName1 & "' conflicts with existing module, project, or object library": Exit Function
        If LCase$(same.Class) <> LCase$(It.Class) Then PutName = "Control must be same type as rest of array": Exit Function
        isGroup = IntoArray(It, same, isGroup, all)
        Exit Function
    ElseIf Respelled <> "" Then
        ' (all of a control array)
        For Each same In all
            If LCase$(same.Name) = LCase$(NewName1) Then same.Name = NewName1
        Next
    End If
    It.Name = NewName1
End Function

Private Function SetIndex(ByVal It As FormItem, ByVal Text As String) As String
    Dim c As FormItem, d As Double, others As Long
    Text = Trim$(Text)
    If Text <> "" Then
        If Not ReadNumber(Text, d) Then SetIndex = BAD_VALUE: Exit Function
        If d <> Fix(d) Or d < 0 Or d > 32767 Then SetIndex = "Invalid control array index": Exit Function
        Text = CStr(CLng(d))
    End If
    For Each c In Tree.All()
        If Not c Is It And LCase$(c.Name) = LCase$(It.Name) Then
            others = others + 1
            If Text <> "" And c.Value("Index") = Text Then SetIndex = "Array already has control at index '" & Text & "'": Exit Function
        End If
    Next
    If Text = "" And others > 0 Then SetIndex = "Can't clear Index property without changing Name" Else PutRow It, "Index", Text
End Function

' The lines of a list, and beside each a number.
Private Sub PutItems(ByVal It As FormItem, ByVal Text As String)
    Dim n As Long, was() As String, k As Long, w() As String
    Text = Replace(Replace(Text, vbCrLf, vbLf), vbCr, vbLf)
    If Right$(Text, 1) = vbLf Then Text = Left$(Text, Len(Text) - 1)
    If Text = "" Then PutRow It, "List", "": PutRow It, "ItemData", "": Exit Sub
    n = UBound(Split(Text, vbLf))
    was = Split(Bin.ListIn(It.Value("ItemData")), vbLf)
    ReDim w(0 To n)
    For k = 0 To n
        w(k) = "0"
        If k <= UBound(was) Then If was(k) <> "" Then w(k) = was(k)
    Next
    ' (numbers that are lost keep their name, for the day when their file comes back)
    If Not Bin.Lacks(It.Value("ItemData")) Then PutRow It, "ItemData", Bin.Keep(Bin.PackList(Join(w, vbLf)), BinName)
    PutRow It, "List", Bin.Keep(Bin.PackList(Text), BinName)
End Sub

Private Sub PutData(ByVal It As FormItem, ByVal Text As String)
    Dim w() As String, k As Long, n As Long, d As Double
    n = UBound(Split(Bin.ListIn(It.Value("List")), vbLf))
    w = Split(Replace(Text, vbCrLf, vbLf), vbLf)
    If Bin.Lacks(It.Value("List")) Then n = UBound(w)
    If n < 0 Then Exit Sub
    ReDim Preserve w(0 To n)
    For k = 0 To n
        If ReadNumber(w(k), d) Then w(k) = CStr(CLng(d)) Else w(k) = "0"
    Next
    PutRow It, "ItemData", Bin.Keep(Bin.PackList(Join(w, vbLf)), BinName)
End Sub

' Prop: which property of the controls it is for.
Public Sub SetFont(ByVal Name As String, ByVal Size As Double, ByVal Charset As Long, ByVal Weight As Long, ByVal Underline As Boolean, ByVal Italic As Boolean, ByVal Strike As Boolean, _
    Optional ByVal Prop As String = "Font", Optional ByRef Problem As String)
    Dim it As FormItem, s As String, f As StdFont, info As PropInfo
    Set f = New StdFont
    f.Name = Name: f.Size = Size: f.Charset = Charset: f.Weight = Weight: f.Underline = Underline: f.Italic = Italic: f.Strikethrough = Strike
    For Each it In Targets()
        s = ""
        If it.OwnClass1 = "" Then If FindProp(BookName(it), Prop, info) Then If info.IsOwn Then s = info.Name
        If s <> "" Then
            Problem = PutOwnValue(it, s, f)
            If Problem <> "" Then GiveUp: Exit Sub
        ElseIf it.OwnClass1 = "" Or HasFont(it) Then
            s = FontLines(it, "Font", f)
            If it.OwnClass1 <> "" And Name = "MS Sans Serif" And Abs(Size - 8.25) < 0.3 And Weight = 400 And Charset = 0 And Not Underline And Not Italic And Not Strike Then s = ""
            it.PutRaw "Font", s
        End If
    Next
    Commit Prop
End Sub

Private Function FontLines(ByVal It As FormItem, ByVal Prop As String, ByVal F As StdFont) As String
    Dim e As String
    e = Tree.LineEnd
    FontLines = "BeginProperty " & Prop & " " & IIf(It.OwnClass1 = "", "{0BE35203-8F91-11CE-9DE3-00AA004BB851} ", "") & e & _
        "   " & It.FileLine("Name", Quoted(F.Name), "") & e & "   " & It.FileLine("Size", SizeText(F.Size), "") & e & _
        "   " & It.FileLine("Charset", CStr(F.Charset), "") & e & "   " & It.FileLine("Weight", CStr(F.Weight), "") & e & _
        "   " & FlagLine(It, "Underline", F.Underline) & e & "   " & FlagLine(It, "Italic", F.Italic) & e & "   " & FlagLine(It, "Strikethrough", F.Strikethrough) & e & "EndProperty" & e
End Function

Private Function FlagLine(ByVal It As FormItem, ByVal Name As String, ByVal Flag As Boolean) As String
    FlagLine = It.FileLine(Name, IIf(Flag, "-1", "0"), IIf(Flag, "True", "False"))
End Function

' The DataFormat of a control.
Public Function FormatOf(ByVal It As FormItem) As StdDataFormat
    Dim s As String
    Set FormatOf = New StdDataFormat
    With FormatOf
        s = Plain(It.Part("DataFormat", "Format"))
        If s <> "" Then .Format = s
        If Val(It.Part("DataFormat", "Type")) >= 0 And Val(It.Part("DataFormat", "Type")) <= 6 Then .Type = Val(It.Part("DataFormat", "Type"))
        If Val(It.Part("DataFormat", "HaveTrueFalseNull")) <> 0 Then
            .TrueValue = TruthOf(Plain(It.Part("DataFormat", "TrueValue")), True)
            .FalseValue = TruthOf(Plain(It.Part("DataFormat", "FalseValue")), False)
            .NullValue = Plain(It.Part("DataFormat", "NullValue"))
        End If
        .FirstDayOfWeek = Val(It.Part("DataFormat", "FirstDayOfWeek"))
        .FirstWeekOfYear = Val(It.Part("DataFormat", "FirstWeekOfYear"))
    End With
End Function

Private Function TruthOf(ByVal Text As String, ByVal Truth As Boolean) As Variant
    If StrComp(Text, IIf(Truth, "True", "False"), vbTextCompare) = 0 Then TruthOf = Truth Else TruthOf = Text
End Function

' A general format has no lines.
Public Sub SetFormat(ByVal F As StdDataFormat)
    Dim it As FormItem, info As PropInfo, s As String, e As String, sort As Long, has As Boolean, lcid As String, t As String
    e = Tree.LineEnd
    t = F.Format
    has = VarType(F.TrueValue) <> vbBoolean Or VarType(F.FalseValue) <> vbBoolean
    If Not IsNull(F.NullValue) Then If CStr(F.NullValue) <> "" Then has = True
    ' (what VB6's dialog shows as its kind)
    Select Case F.Type
    Case fmtBoolean: sort = 7
    Case fmtCheckbox: sort = 8
    Case fmtPicture: sort = 9
    Case fmtCustom
        If InStr(t, "E+") > 0 Then
            sort = 6
        ElseIf Right$(t, 1) = "%" Then
            sort = 5
        ElseIf InStr(t, "0") > 0 Then
            sort = IIf(InStr(t, """") > 0, 2, 1)
        ElseIf InStr(1, t, "h", vbTextCompare) > 0 Or InStr(1, t, " Time", vbTextCompare) > 0 Then
            sort = 4
        ElseIf InStr(1, t, "y", vbTextCompare) > 0 Or InStr(1, t, "d", vbTextCompare) > 0 Then
            sort = 3
        End If
    End Select
    For Each it In Targets()
        If FindProp(BookName(it), "DataFormat", info) Then
            If info.Kind = PK_FORMAT Then
                s = ""
                If F.Type <> fmtGeneral Or t <> "" Then
                    lcid = it.Part("DataFormat", "LCID"): If lcid = "" Then lcid = "1033"
                    s = "BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} " & e & _
                        "   " & it.FileLine("Type", CStr(F.Type), "") & e & "   " & it.FileLine("Format", Quoted(t), "") & e & _
                        "   " & it.FileLine("HaveTrueFalseNull", IIf(has, "1", "0"), "") & e
                    If has Then s = s & "   " & it.FileLine("TrueValue", Quoted(TruthText(F.TrueValue)), "") & e & "   " & it.FileLine("FalseValue", Quoted(TruthText(F.FalseValue)), "") & e & _
                        "   " & it.FileLine("NullValue", Quoted(TruthText(F.NullValue)), "") & e
                    s = s & "   " & it.FileLine("FirstDayOfWeek", CStr(F.FirstDayOfWeek), "") & e & "   " & it.FileLine("FirstWeekOfYear", CStr(F.FirstWeekOfYear), "") & e & _
                        "   " & it.FileLine("LCID", lcid, "") & e & "   " & it.FileLine("SubFormatType", CStr(sort), "") & e & "EndProperty" & e
                End If
                it.PutRaw "DataFormat", s
            End If
        End If
    Next
    Commit "DataFormat"
End Sub

Private Function TruthText(ByVal V As Variant) As String
    If IsNull(V) Then Exit Function
    If VarType(V) = vbBoolean Then TruthText = IIf(V, "True", "False") Else TruthText = CStr(V)
End Function

' File: the bytes of a picture's file, a letter for each; "" takes the picture away.
Public Sub SetPicture(ByVal Name As String, ByVal File As String, Optional ByRef Problem As String)
    Dim it As FormItem, info As PropInfo, v As String, p As StdPicture
    If File <> "" Then v = Bin.Keep(Bin.PackPicture(File), BinName)
    For Each it In Targets()
        If FindProp(BookName(it), Name, info) Then
            If info.IsOwn Then
                If File = "" Then Set p = LoadPicture() Else Set p = PictureFrom(File)
                Problem = PutOwnValue(it, info.Name, p)
                If Problem <> "" Then GiveUp: Exit Sub
            Else
                PutRow it, info.Name, v
            End If
        End If
    Next
    Commit Name
End Sub

' "Object = "{...}#2.0#0"; "FILE.OCX"" at the top: the form uses a control of that library. Before AddControl, which makes the step.
Public Sub UseLibrary(ByVal Line As String)
    If InStr(1, Tree.Front, Line, vbTextCompare) = 0 Then Tree.Front = Tree.Front & Line & Tree.LineEnd
End Sub

' The Attribute lines.
Public Sub PutBack(ByVal Lines As String)
    Tree.Back = Lines
    Commit "Attributes"
End Sub

' The name of the form and of its module, given elsewhere (the project).
Public Sub RenameRoot(ByVal NewName1 As String)
    If PutName(Tree.Root, NewName1) = "" Then Commit "Name"
End Sub
