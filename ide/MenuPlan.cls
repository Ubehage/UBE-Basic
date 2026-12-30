VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MenuPlan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The menus of a form as the lines of the menu editor: each with how deep it stands. Without a window (ide/DESIGN.md "The menu editor").
Option Explicit

Private Const DEEPEST As Long = 5         ' VB6: five submenus below each other

Private mItem() As FormItem               ' copies without what is on them; Tag: how deep, 0 is the menu bar
Private mCount As Long
Private mPlan As Designer

Public Sub Take(ByVal Plan As Designer)
    Dim c As FormItem
    Set mPlan = Plan
    mCount = 0
    ReDim mItem(0 To 15)
    For Each c In Plan.Root.Kids
        If Plan.Tree.LayerOf(c) = 2 Then TakeOne c, 0
    Next
End Sub

Private Sub TakeOne(ByVal It As FormItem, ByVal Depth As Long)
    Dim c As FormItem
    Insert mCount, Depth
    Set c = It.Copy()
    Set c.Kids = New Collection
    c.Tag = Depth
    Set mItem(mCount - 1) = c
    For Each c In It.Kids
        TakeOne c, Depth + 1
    Next
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Item(ByVal Index As Long) As FormItem
    Set Item = mItem(Index)
End Property

Public Property Get Depth(ByVal Index As Long) As Long
    Depth = mItem(Index).Tag
End Property

' The first line behind Index that does not hang below it.
Public Function EndOf(ByVal Index As Long) As Long
    EndOf = Index + 1
    Do While EndOf < mCount
        If mItem(EndOf).Tag <= mItem(Index).Tag Then Exit Do
        EndOf = EndOf + 1
    Loop
End Function

Private Function ParentOf(ByVal Index As Long) As Long
    ParentOf = Index - 1
    Do While ParentOf >= 0
        If mItem(ParentOf).Tag < mItem(Index).Tag Then Exit Do
        ParentOf = ParentOf - 1
    Loop
End Function

Public Function IsEmpty1(ByVal Index As Long) As Boolean
    IsEmpty1 = (mItem(Index).Name = "" And Caption(Index) = "")
End Function

Public Property Get Caption(ByVal Index As Long) As String
    Caption = mPlan.Shown(mItem(Index), "Caption")
End Property

Public Property Get Shown(ByVal Index As Long, ByVal Prop As String) As String
    Shown = mPlan.Shown(mItem(Index), Prop)
End Property

' "" or what is wrong with it.
Public Function Put(ByVal Index As Long, ByVal Prop As String, ByVal Text As String) As String
    If Prop = "(Name)" Then mItem(Index).Name = Trim$(Text) Else Put = mPlan.PutMenuValue(mItem(Index), Prop, Text)
End Function

Public Property Get Flag(ByVal Index As Long, ByVal Prop As String) As Boolean
    Flag = (Shown(Index, Prop) = "True")
End Property

' ---------------------------------------------------------------- the lines

Public Sub Insert(ByVal Index As Long, ByVal Depth As Long)
    Dim k As Long, c As FormItem
    If mCount > UBound(mItem) Then ReDim Preserve mItem(0 To mCount * 2)
    For k = mCount To Index + 1 Step -1
        Set mItem(k) = mItem(k - 1)
    Next
    Set c = New FormItem
    c.Class = "VB.Menu"
    c.PutValue "Caption", """"""
    c.Tag = Depth
    Set mItem(Index) = c
    mCount = mCount + 1
End Sub

' What hangs below the line moves up to its place.
Public Sub Delete(ByVal Index As Long)
    Dim k As Long
    For k = Index + 1 To EndOf(Index) - 1
        mItem(k).Tag = mItem(k).Tag - 1
    Next
    For k = Index To mCount - 2
        Set mItem(k) = mItem(k + 1)
    Next
    mCount = mCount - 1
    Set mItem(mCount) = Nothing
End Sub

' The line, with what hangs below it, one step deeper or less deep.
Public Function MayShift(ByVal Index As Long, ByVal By As Long) As Boolean
    Dim k As Long
    If Index < 0 Or Index >= mCount Then Exit Function
    If By < 0 Then MayShift = mItem(Index).Tag > 0: Exit Function
    If Index = 0 Then Exit Function
    If mItem(Index).Tag > mItem(Index - 1).Tag Then Exit Function
    For k = Index To EndOf(Index) - 1
        If mItem(k).Tag >= DEEPEST Then Exit Function
    Next
    MayShift = True
End Function

Public Sub Shift(ByVal Index As Long, ByVal By As Long)
    Dim k As Long, e As Long
    If Not MayShift(Index, By) Then Exit Sub
    e = EndOf(Index)
    For k = Index To e - 1
        mItem(k).Tag = mItem(k).Tag + By
    Next
End Sub

Public Function MayMove(ByVal Index As Long, ByVal By As Long) As Boolean
    If Index < 0 Or Index >= mCount Then Exit Function
    If By < 0 Then MayMove = Index > 0 Else MayMove = EndOf(Index) < mCount
End Function

' The line, with what hangs below it, up or down: over the whole line beside it, or out of its submenu into the one before or behind it.
' Returns where it is now.
Public Function MoveIt(ByVal Index As Long, ByVal By As Long) As Long
    Dim e As Long, n As Long, k As Long, d As Long, at As Long, most As Long, list() As FormItem
    MoveIt = Index
    If Not MayMove(Index, By) Then Exit Function
    e = EndOf(Index): n = e - Index: d = mItem(Index).Tag
    If By < 0 Then
        at = Index - 1
        Do While mItem(at).Tag > d
            at = at - 1
        Loop
    Else
        at = e + 1
        If mItem(e).Tag = d Then at = EndOf(e)
    End If
    ReDim list(0 To n - 1)
    For k = 0 To n - 1: Set list(k) = mItem(Index + k): Next
    If By < 0 Then
        For k = Index - 1 To at Step -1: Set mItem(k + n) = mItem(k): Next
    Else
        For k = e To at - 1: Set mItem(k - n) = mItem(k): Next
        at = at - n
    End If
    ' never more than one step deeper than the line above
    If at > 0 Then most = mItem(at - 1).Tag + 1
    If most > d Then most = d
    For k = 0 To n - 1
        list(k).Tag = list(k).Tag - d + most
        Set mItem(at + k) = list(k)
    Next
    MoveIt = at
End Function

' A name for a line that has none: mnuFile, mnuFileOpen, mnuFileBar1.
Public Function NameFor(ByVal Index As Long) As String
    Dim s As String, k As Long, c As String, p As Long, n As Long, stem As String, up As Boolean
    s = Caption(Index)
    k = InStr(s, vbTab)
    If k > 0 Then s = Left$(s, k - 1)
    p = ParentOf(Index)
    If p >= 0 Then stem = mItem(p).Name
    If stem = "" Then stem = "mnu"
    If s = "-" Then
        stem = stem & "Bar": n = 1
    Else
        up = True
        For k = 1 To Len(s)
            c = Mid$(s, k, 1)
            If LCase$(c) <> UCase$(c) Or (c >= "0" And c <= "9") Then
                If up Then c = UCase$(c)
                stem = stem & c: up = False
            ElseIf c = " " Then
                up = True
            End If
        Next
        If Right$(stem, 3) = "mnu" And p < 0 Then Exit Function
    End If
    stem = Left$(stem, 36)
    Do
        NameFor = stem & IIf(n = 0, "", CStr(n))
        If Not IsTaken(NameFor, Index) Then Exit Do
        n = n + 1
    Loop
End Function

Private Function IsTaken(ByVal Name As String, ByVal But As Long) As Boolean
    Dim k As Long
    For k = 0 To mCount - 1
        If k <> But Then If LCase$(mItem(k).Name) = LCase$(Name) Then IsTaken = True: Exit Function
    Next
    IsTaken = (mPlan.NameProblem(Name) <> "")
End Function

' ---------------------------------------------------------------- what VB6 does not let through

' "" or the first thing that is wrong, with its line and property.
Public Function Problem(ByRef At As Long, ByRef Prop As String) As String
    Dim k As Long, j As Long, s As String, isBar As Boolean, keys As String, w As String, lists As Long, seen As Boolean, isParent As Boolean
    keys = "|"
    For k = 0 To mCount - 1
        If Not (IsEmpty1(k) And EndOf(k) = k + 1) Then
            At = k
            isBar = (Caption(k) = "-")
            isParent = (EndOf(k) > k + 1)
            Prop = "(Name)"
            If mItem(k).Name = "" Then Problem = "Menu control must have a name": Exit Function
            Problem = mPlan.NameProblem(mItem(k).Name)
            If Problem <> "" Then Exit Function
            Prop = "Index"
            Problem = ArrayProblem(k)
            If Problem <> "" Then Exit Function
            Prop = "Caption"
            If k > 0 Then If mItem(k).Tag > mItem(k - 1).Tag + 1 Then Problem = "Menu item skipped a level": Exit Function
            If k = 0 And mItem(k).Tag > 0 Then Problem = "Menu item skipped a level": Exit Function
            If isBar And (isParent Or mItem(k).Tag = 0) Then Problem = "Cannot use separator bar as menu name for this control": Exit Function
            w = Shown(k, "Shortcut")
            If isBar Then
                Prop = "Shortcut"
                If Flag(k, "Checked") Or Not Flag(k, "Enabled") Or w <> "(None)" Then Problem = "Separator may not be checked or disabled, or have a shortcut key": Exit Function
            End If
            Prop = "Checked"
            If Flag(k, "Checked") And (isParent Or mItem(k).Tag = 0) Then Problem = "Can't put check mark here": Exit Function
            Prop = "Shortcut"
            If w <> "(None)" Then
                If mItem(k).Tag = 0 Then Problem = "Can't assign shortcut key to a top level menu": Exit Function
                If InStr(keys, "|" & w & "|") > 0 Then Problem = "Shortcut key already assigned": Exit Function
                keys = keys & w & "|"
            End If
            Prop = "WindowList"
            If Flag(k, "WindowList") Then
                If isBar Then Problem = "Separator may not be the Window List menu": Exit Function
                lists = lists + 1
                If lists > 1 Then Problem = "Can't have more than one Window List menu": Exit Function
            End If
            Prop = "NegotiatePosition"
            If mItem(k).Tag > 0 And Val(Shown(k, "NegotiatePosition")) <> 0 Then Problem = "Only Top Level Menus can have non-zero NegotiatePosition": Exit Function
            If isParent Then
                seen = False
                For j = k + 1 To EndOf(k) - 1
                    If mItem(j).Tag = mItem(k).Tag + 1 And Flag(j, "Visible") Then seen = True: Exit For
                Next
                Prop = "Visible": At = k + 1
                If Not seen Then Problem = "At least one submenu item must be visible": Exit Function
            End If
        End If
    Next
    At = -1: Prop = ""
End Function

' The elements of a control array follow each other in one submenu, and their numbers rise.
Private Function ArrayProblem(ByVal Index As Long) As String
    Dim k As Long, n As String
    n = LCase$(mItem(Index).Name)
    For k = Index - 1 To 0 Step -1
        If LCase$(mItem(k).Name) = n Then
            If Shown(Index, "Index") = "" Or Shown(k, "Index") = "" Then ArrayProblem = "Menu control array element must have an index": Exit Function
            If mItem(k).Tag <> mItem(Index).Tag Or EndOf(k) <> Index Then ArrayProblem = "Menu control array elements must be contiguous and within the same submenu": Exit Function
            If Val(Shown(k, "Index")) >= Val(Shown(Index, "Index")) Then ArrayProblem = "Menu control array indexes must be in ascending order"
            Exit Function
        End If
    Next
End Function

' The form gets them; one step for Undo. Lines with neither a caption nor a name are left out.
Public Sub Give()
    Dim list As Collection, k As Long
    Set list = New Collection
    For k = 0 To mCount - 1
        If mItem(k).Name <> "" Then list.Add mItem(k).Copy(): list(list.Count).Tag = mItem(k).Tag
    Next
    mPlan.PutMenus list
End Sub
