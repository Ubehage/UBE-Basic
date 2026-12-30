Attribute VB_Name = "XWindows"
' The windows of a program with forms on Linux (compiler/DESIGN.md "Forms on Linux"): the tree of them, their places, what of them can be seen,
' and what has to be painted. Each window is one of X's, but all of a top window is drawn into one picture in memory, its sheet.
Option Explicit

Public PerThread Root As WinData            ' stands for the screen: its children are the top windows, the front one first
Private PerThread mSlots() As WinData       ' the windows by handle
Private PerThread mLast As Long             ' the last slot: a power of 2, less 1
Private PerThread mUsed As Long             ' slots that hold a window or held one
Private PerThread mGoneMark As WinData      ' in the slots of windows that are gone

Private PerThread mDcs() As LongLong        ' the open device contexts of windows, their windows, and which part they draw in (AreaOf)
Private PerThread mDcWnds() As LongLong
Private PerThread mDcParts() As Long
Private PerThread mDcCount As Long
Private PerThread mBlank As LongLong        ' a bitmap of one pixel, for what is not on a sheet
Public PerThread PaintsWait As Boolean      ' a window may have something to paint

Public Const PART_CLIENT As Long = 0      ' the client area, without the children when the style says so
Public Const PART_ALL As Long = 1         ' all of the window with its children
Public Const PART_FRAME As Long = 2       ' what is not client area
Public Const PART_INSIDE As Long = 3      ' the client area with the children

' ---------------------------------------------------------------- finding them

Public Sub StartWindows()
    If ProjectStyled <> 0 Then SysLin.ThemeEntry = AddressOf Styles.SetWindowTheme
    ReDim mSlots(0 To 255)
    mLast = 255
    Set Root = New WinData
    Set mGoneMark = New WinData
    ReDim mDcs(0 To 15): ReDim mDcWnds(0 To 15): ReDim mDcParts(0 To 15)
End Sub

Public Function WinOf(ByVal Handle As LongLong) As WinData
    Dim i As Long
    If Handle = 0 Or Root Is Nothing Then Exit Function
    i = Handle And mLast
    Do Until mSlots(i) Is Nothing
        If mSlots(i).Handle = Handle Then Set WinOf = mSlots(i): Exit Function
        i = (i + 1) And mLast
    Loop
End Function

Public Sub Enter(ByVal w As WinData)
    Dim old() As WinData, i As Long, n As Long
    If mUsed * 2 > mLast Then
        n = mLast
        ReDim old(0 To n)
        For i = 0 To n: Set old(i) = mSlots(i): Next
        mLast = n * 2 + 1: mUsed = 0
        ReDim mSlots(0 To mLast)
        For i = 0 To n
            If Not old(i) Is Nothing Then If old(i).Handle <> 0 Then PutIn old(i)
        Next
    End If
    PutIn w
End Sub

Private Sub PutIn(ByVal w As WinData)
    Dim i As Long
    i = w.Handle And mLast
    Do Until mSlots(i) Is Nothing
        i = (i + 1) And mLast
    Loop
    Set mSlots(i) = w
    mUsed = mUsed + 1
End Sub

Public Sub Leave(ByVal w As WinData)
    Dim i As Long
    i = w.Handle And mLast
    Do Until mSlots(i) Is Nothing
        If mSlots(i) Is w Then Set mSlots(i) = mGoneMark: Exit Sub
        i = (i + 1) And mLast
    Loop
End Sub

' The window it is a part of; the screen for a top window.
Public Function ParentOf(ByVal w As WinData) As WinData
    If w.Parent = 0 Then Set ParentOf = Root Else Set ParentOf = WinOf(w.Parent)
End Function

Public Function TopOf(ByVal w As WinData) As WinData
    Set TopOf = w
    Do While TopOf.Parent <> 0
        Set TopOf = WinOf(TopOf.Parent)
    Loop
End Function

' Is it in w, at any depth?
Public Function IsInside(ByVal w As WinData, ByVal Other As WinData) As Boolean
    Do While Not Other Is Nothing
        If Other.Parent = 0 Then Exit Function
        Set Other = WinOf(Other.Parent)
        If Other Is w Then IsInside = True: Exit Function
    Loop
End Function

' It is shown, and so is everything that it is in.
Public Function IsSeen(ByVal w As WinData) As Boolean
    Do While w.IsShown
        If w.Parent = 0 Then IsSeen = True: Exit Function
        Set w = WinOf(w.Parent)
    Loop
End Function

' ---------------------------------------------------------------- their order

Public Sub TakeOut(ByVal w As WinData)
    Dim p As WinData, k As WinData
    Set p = ParentOf(w)
    If p Is Nothing Then Exit Sub
    If p.FirstKid Is w Then
        Set p.FirstKid = w.NextKid
    Else
        Set k = p.FirstKid
        Do Until k Is Nothing
            If k.NextKid Is w Then Set k.NextKid = w.NextKid: Exit Do
            Set k = k.NextKid
        Loop
    End If
    Set w.NextKid = Nothing
End Sub

' After: 0 in front, 1 at the back, -1 in front of all, -2 behind those that are always in front, else the window that comes before it.
Public Sub PutAfter(ByVal w As WinData, ByVal After As LongLong)
    Dim p As WinData, k As WinData, last As WinData
    Set p = ParentOf(w)
    If After = 0 Or After = -1 Or After = -2 Then
        If p Is Root Then
            ' (those that are always in front stay there)
            If (w.ExStyle And 8) = 0 Then
                Set k = p.FirstKid
                Do Until k Is Nothing
                    If (k.ExStyle And 8) = 0 Then Exit Do
                    Set last = k
                    Set k = k.NextKid
                Loop
            End If
        End If
    Else
        Set k = p.FirstKid
        Do Until k Is Nothing
            Set last = k
            If k.Handle = After Then Exit Do
            Set k = k.NextKid
        Loop
    End If
    If last Is Nothing Then
        Set w.NextKid = p.FirstKid
        Set p.FirstKid = w
    Else
        Set w.NextKid = last.NextKid
        Set last.NextKid = w
    End If
End Sub

' The one before it, 0 when it is the first.
Public Function BeforeIt(ByVal w As WinData) As LongLong
    Dim k As WinData
    Set k = ParentOf(w).FirstKid
    Do Until k Is Nothing
        If k Is w Then Exit Function
        BeforeIt = k.Handle
        Set k = k.NextKid
    Loop
    BeforeIt = 0
End Function

' ---------------------------------------------------------------- places

' Its outer corner on its sheet. Gives the window that has the sheet.
Public Function PlaceOn(ByVal w As WinData, ByRef X As Long, ByRef Y As Long) As WinData
    Dim p As WinData
    X = -w.OutLeft: Y = -w.OutTop
    Do While w.Parent <> 0 And Not w.IsAlone
        Set p = WinOf(w.Parent)
        X = X + w.X + p.InLeft - p.OutLeft
        Y = Y + w.Y + p.InTop - p.OutTop
        Set w = p
    Loop
    Set PlaceOn = w
End Function

' The corner of its client area on the screen.
Public Sub ClientPlace(ByVal w As WinData, ByRef X As Long, ByRef Y As Long)
    X = 0: Y = 0
    Do
        X = X + w.X + w.InLeft
        Y = Y + w.Y + w.InTop
        If w.Parent = 0 Then Exit Do
        Set w = WinOf(w.Parent)
    Loop
    If w.Host <> 0 Then
        Dim hx As Long, hy As Long
        HostPlace w, hx, hy
        X = X + hx: Y = Y + hy
    End If
End Sub

' What of it can be seen, on the sheet: nothing when it is hidden.
Public Function AreaOf(ByVal w As WinData, ByVal Part As Long) As RectList
    Dim a As RectList, x As Long, y As Long, sheet As WinData, p As WinData
    Set a = New RectList
    Set AreaOf = a
    If Not w.IsAlone Then If Not IsSeen(w) Then Exit Function
    Set sheet = PlaceOn(w, x, y)
    Select Case Part
    Case PART_ALL
        a.Add x, y, x + w.W, y + w.H
    Case PART_FRAME
        a.Add x, y, x + w.W, y + w.H
        a.Remove x + w.InLeft, y + w.InTop, x + w.InLeft + w.ClientW, y + w.InTop + w.ClientH
    Case Else
        a.Add x + w.InLeft, y + w.InTop, x + w.InLeft + w.ClientW, y + w.InTop + w.ClientH
        If Part = PART_CLIENT And (w.Style And &H2000000) <> 0 Then TakeKids a, w, x + w.InLeft, y + w.InTop, Nothing
    End Select
    KeepShape a, w
    Do Until w Is sheet
        Set p = WinOf(w.Parent)
        PlaceOn p, x, y
        x = x + p.InLeft: y = y + p.InTop
        a.Keep x, y, x + p.ClientW, y + p.ClientH
        KeepShape a, p
        If (w.Style And &H4000000) <> 0 Then TakeKids a, p, x, y, w
        Set w = p
    Loop
    a.Keep 0, 0, w.W - w.OutLeft - w.OutRight, w.H - w.OutTop - w.OutBottom
End Function

Private Sub KeepShape(ByVal a As RectList, ByVal w As WinData)
    Dim s As RectList, x As Long, y As Long
    If w.Shape Is Nothing Then Exit Sub
    PlaceOn w, x, y
    Set s = New RectList
    s.CopyOf w.Shape
    s.Shift x, y
    a.KeepList s
End Sub

' Without the children of w that can be seen, down to the one called Last. X, Y: the corner of w's client area.
Private Sub TakeKids(ByVal a As RectList, ByVal w As WinData, ByVal X As Long, ByVal Y As Long, ByVal Last As WinData)
    Dim k As WinData, s As RectList
    Set k = w.FirstKid
    Do Until k Is Nothing Or k Is Last
        ' (WS_EX_TRANSPARENT: what is behind it is painted under it)
        If k.IsShown And (k.ExStyle And 32) = 0 Then
            If k.Shape Is Nothing Then
                a.Remove X + k.X, Y + k.Y, X + k.X + k.W, Y + k.Y + k.H
            Else
                Set s = New RectList
                s.CopyOf k.Shape
                s.Shift X + k.X, Y + k.Y
                a.RemoveList s
            End If
        End If
        Set k = k.NextKid
    Loop
End Sub

' ---------------------------------------------------------------- device contexts

' A device context for a part of a window; the window's own when it has one.
Public Function OpenDc(ByVal w As WinData, ByVal Part As Long) As LongLong
    If Part <> PART_FRAME And (w.Kind.Style And 32) <> 0 Then
        If w.OwnDc = 0 Then
            w.OwnDc = Gdi.GdiWindowDc(BlankBitmap(), 0, 0, 0, 0)
            Remember w.OwnDc, w, Part
            FitDc mDcCount - 1
        End If
        OpenDc = w.OwnDc
    Else
        OpenDc = Gdi.GdiWindowDc(BlankBitmap(), 0, 0, 0, 0)
        Remember OpenDc, w, Part
        FitDc mDcCount - 1
    End If
End Function

Private Sub Remember(ByVal Dc As LongLong, ByVal w As WinData, ByVal Part As Long)
    If mDcCount > UBound(mDcs) Then
        ReDim Preserve mDcs(0 To mDcCount * 2): ReDim Preserve mDcWnds(0 To mDcCount * 2): ReDim Preserve mDcParts(0 To mDcCount * 2)
    End If
    mDcs(mDcCount) = Dc: mDcWnds(mDcCount) = w.Handle: mDcParts(mDcCount) = Part
    mDcCount = mDcCount + 1
End Sub

Public Function BlankBitmap() As LongLong
    Dim h(0 To 9) As Long, bits As LongLong
    If mBlank = 0 Then
        h(0) = 40: h(1) = 1: h(2) = -1: h(3) = &H200001
        mBlank = Gdi.CreateDIBSection(0, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    End If
    BlankBitmap = mBlank
End Function

Private Sub FitDc(ByVal i As Long)
    Dim w As WinData, a As RectList
    Set w = WinOf(mDcWnds(i))
    If w Is Nothing Then Exit Sub
    Set a = AreaOf(w, mDcParts(i))
    SetArea mDcs(i), w, mDcParts(i), a
End Sub

' Dc draws in the area a (on the sheet); 0,0 is the corner of the client area, or of the window for its frame.
Public Sub SetArea(ByVal Dc As LongLong, ByVal w As WinData, ByVal Part As Long, ByVal a As RectList)
    Dim sheet As WinData, x As Long, y As Long
    Set sheet = PlaceOn(w, x, y)
    If Part <> PART_FRAME And Part <> PART_ALL Then x = x + w.InLeft: y = y + w.InTop
    If sheet.Sheet = 0 Then
        Gdi.GdiSetArea Dc, BlankBitmap(), x, y, 0, 0
    Else
        Gdi.GdiSetArea Dc, sheet.Sheet, x, y, a.Place(), a.Count
    End If
End Sub

' Its windows were moved, shown, hidden or put in another order: the open contexts of all in Top draw in new areas.
Public Sub FitDcs(ByVal Top As WinData)
    Dim i As Long, w As WinData
    For i = 0 To mDcCount - 1
        Set w = WinOf(mDcWnds(i))
        If Not w Is Nothing Then If TopOf(w) Is Top Then FitDc i
    Next
End Sub

' False when Dc is a window's own, which stays, or none of these.
Public Function CloseDc(ByVal Dc As LongLong) As Boolean
    Dim i As Long, w As WinData
    For i = mDcCount - 1 To 0 Step -1
        If mDcs(i) = Dc Then
            Set w = WinOf(mDcWnds(i))
            If Not w Is Nothing Then If w.OwnDc = Dc Then Exit Function
            Forget i
            CloseDc = True
            Exit Function
        End If
    Next
End Function

Private Sub Forget(ByVal i As Long)
    Gdi.DeleteDC mDcs(i)
    mDcCount = mDcCount - 1
    mDcs(i) = mDcs(mDcCount): mDcWnds(i) = mDcWnds(mDcCount): mDcParts(i) = mDcParts(mDcCount)
End Sub

' The window is gone, and its contexts with it.
Public Sub DropDcs(ByVal Handle As LongLong)
    Dim i As Long
    For i = mDcCount - 1 To 0 Step -1
        If mDcWnds(i) = Handle Then Forget i
    Next
End Sub

' The window that a context belongs to, 0 for another one.
Public Function WindowOfDc(ByVal Dc As LongLong) As LongLong
    Dim i As Long
    For i = 0 To mDcCount - 1
        If mDcs(i) = Dc Then WindowOfDc = mDcWnds(i): Exit Function
    Next
End Function

' ---------------------------------------------------------------- the sheet

' The sheet of a top window is large enough for it. (It grows in steps: a window whose edge is dragged would need a new one all the time.)
Public Sub FitSheet(ByVal w As WinData, ByVal Wide As Long, ByVal High As Long)
    Dim h(0 To 9) As Long, bits As LongLong, made As LongLong, ww As Long, hh As Long, y As Long, n As Long
    If Wide < 1 Then Wide = 1
    If High < 1 Then High = 1
    If w.Sheet <> 0 Then If w.SheetW >= Wide And w.SheetH >= High And w.SheetW <= Wide + 512 And w.SheetH <= High + 512 Then Exit Sub
    ww = (Wide + 127) And Not 127: hh = (High + 127) And Not 127
    h(0) = 40: h(1) = ww: h(2) = -hh: h(3) = &H200001
    made = Gdi.CreateDIBSection(0, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    If made = 0 Then RaiseNumber 7
    DrawLock
    If w.Sheet <> 0 Then
        n = IIf(ww < w.SheetW, ww, w.SheetW) * 4
        For y = 0 To IIf(hh < w.SheetH, hh, w.SheetH) - 1
            MemCopy bits + CLngLng(y) * ww * 4, w.Bits + CLngLng(y) * w.SheetW * 4, n
        Next
    End If
    ' (what was drawn but is not on the screen yet)
    DirtyInto w
    DropSheet w
    w.Sheet = made: w.Bits = bits: w.SheetW = ww: w.SheetH = hh
    DrawUnlock
End Sub

' Keeps what the sheet says was drawn, in Todo.
Public Sub DirtyInto(ByVal w As WinData)
    Dim r(0 To 3) As Long
    If w.Sheet = 0 Then Exit Sub
    If Gdi.GdiDirty(w.Sheet, r) Then
        If w.Todo Is Nothing Then Set w.Todo = New RectList
        w.Todo.Add r(0), r(1), r(2), r(3)
    End If
End Sub

Public Sub DropSheet(ByVal w As WinData)
    If w.Image <> 0 Then XLib.XFree w.Image: w.Image = 0       ' (only the XImage itself: the bits are the bitmap's)
    If w.Sheet <> 0 Then Gdi.DeleteObject w.Sheet: w.Sheet = 0: w.Bits = 0
End Sub

' Moves what stands on a sheet: Area is where it comes from.
Public Sub MoveBits(ByVal sheet As WinData, ByVal Area As RectList, ByVal Dx As Long, ByVal Dy As Long)
    Dim r(0 To 3) As Long, i As Long, y As Long, n As Long, line As LongLong, hold() As Byte, at As LongLong
    If sheet.Sheet = 0 Or Area.Count = 0 Or (Dx = 0 And Dy = 0) Then Exit Sub
    line = sheet.SheetW * 4&
    ' All of it is read before anything is written.
    For i = 0 To Area.Count - 1
        Area.Item i, r
        at = at + CLngLng(r(2) - r(0)) * (r(3) - r(1)) * 4
    Next
    ReDim hold(0 To at - 1)
    at = VarPtr(hold(0))
    For i = 0 To Area.Count - 1
        Area.Item i, r
        n = (r(2) - r(0)) * 4
        For y = r(1) To r(3) - 1
            MemCopy at, sheet.Bits + y * line + r(0) * 4, n
            at = at + n
        Next
    Next
    at = VarPtr(hold(0))
    For i = 0 To Area.Count - 1
        Area.Item i, r
        n = (r(2) - r(0)) * 4
        For y = r(1) To r(3) - 1
            MemCopy sheet.Bits + (y + Dy) * line + (r(0) + Dx) * 4, at, n
            at = at + n
        Next
        Gdi.GdiMark sheet.Sheet, r(0) + Dx, r(1) + Dy, r(2) + Dx, r(3) + Dy
    Next
End Sub

' ---------------------------------------------------------------- what has to be painted

' Area (on the sheet) of w and all that is in it has to be painted again.
Public Sub Spoil(ByVal w As WinData, ByVal Area As RectList, ByVal Back As Boolean)
    Dim x As Long, y As Long
    If Area.Count = 0 Then Exit Sub
    PlaceOn w, x, y
    SpoilAt w, Area, x, y, Back
End Sub

Private Sub SpoilAt(ByVal w As WinData, ByVal Area As RectList, ByVal X As Long, ByVal Y As Long, ByVal Back As Boolean)
    Dim a As RectList, k As WinData, b(0 To 3) As Long
    If Not w.IsShown And Not w.IsAlone Then Exit Sub
    Set a = New RectList
    a.CopyOf Area
    a.Keep X, Y, X + w.W, Y + w.H
    If a.Count = 0 Then Exit Sub
    If Not w.NoDraw Then
        If w.InLeft Or w.InTop Or w.InRight Or w.InBottom Then
            If Not w.DirtyFrame Then
                a.Remove X + w.InLeft, Y + w.InTop, X + w.InLeft + w.ClientW, Y + w.InTop + w.ClientH
                If a.Count > 0 Then w.DirtyFrame = True: PaintsWait = True
                a.CopyOf Area
            End If
        End If
    End If
    X = X + w.InLeft: Y = Y + w.InTop
    a.Keep X, Y, X + w.ClientW, Y + w.ClientH
    If a.Count = 0 Then Exit Sub
    Set k = w.FirstKid
    Do Until k Is Nothing
        If k.IsShown Then SpoilAt k, a, X + k.X, Y + k.Y, Back
        Set k = k.NextKid
    Loop
    a.Shift -X, -Y
    If Not w.NoDraw Then AddDirty w, a, Back
End Sub

' Area is in the client area of w.
Public Sub AddDirty(ByVal w As WinData, ByVal Area As RectList, ByVal Back As Boolean)
    If w.Dirty Is Nothing Then Set w.Dirty = New RectList
    If w.Dirty.Count > 60 Then
        ' (many small pieces take longer than one large)
        Dim b(0 To 3) As Long
        w.Dirty.Bounds b
        w.Dirty.Clear
        w.Dirty.Add b(0), b(1), b(2), b(3)
    End If
    w.Dirty.AddList Area
    If Back Then w.DirtyBack = True
    PaintsWait = True
End Sub

' InvalidateRect; P 0: the whole client area. WithKids: RedrawWindow with RDW_ALLCHILDREN.
Public Sub SpoilRect(ByVal w As WinData, ByVal P As LongLong, ByVal Back As Boolean, Optional ByVal WithKids As Boolean)
    Dim a As RectList, x As Long, y As Long, k As WinData
    If w.NoDraw Then Exit Sub
    If Not w.IsAlone Then If Not IsSeen(w) Then Exit Sub
    Set a = New RectList
    If P = 0 Then a.Add 0, 0, w.ClientW, w.ClientH Else a.Add MemLong(P), MemLong(P + 4), MemLong(P + 8), MemLong(P + 12)
    a.Keep 0, 0, w.ClientW, w.ClientH
    If a.Count = 0 Then Exit Sub
    AddDirty w, a, Back
    If (WithKids Or (w.Style And &H2000000) = 0) And Not w.FirstKid Is Nothing Then
        PlaceOn w, x, y
        x = x + w.InLeft: y = y + w.InTop
        a.Shift x, y
        Set k = w.FirstKid
        Do Until k Is Nothing
            If k.IsShown Then SpoilAt k, a, x + k.X, y + k.Y, Back
            Set k = k.NextKid
        Loop
    End If
End Sub

' Nothing of it, or of what is in it, has to be painted any more.
Public Sub Unspoil(ByVal w As WinData)
    Dim k As WinData
    If Not w.Dirty Is Nothing Then w.Dirty.Clear
    w.DirtyBack = False: w.DirtyFrame = False
    Set k = w.FirstKid
    Do Until k Is Nothing
        Unspoil k
        Set k = k.NextKid
    Loop
End Sub

' What has to be painted of the client area and can be seen, on the sheet; Nothing for nothing.
Public Function ToPaint(ByVal w As WinData) As RectList
    Dim a As RectList, x As Long, y As Long, d As RectList
    If w.Dirty Is Nothing Then Exit Function
    If w.Dirty.Count = 0 Then Exit Function
    Set a = AreaOf(w, PART_CLIENT)
    PlaceOn w, x, y
    Set d = New RectList
    d.CopyOf w.Dirty
    d.Shift x + w.InLeft, y + w.InTop
    a.KeepList d
    If a.Count = 0 Then w.Dirty.Clear: w.DirtyBack = False: Exit Function
    Set ToPaint = a
End Function

' The next window that has something to paint, the parent before what is in it; Nothing when all is done. Within: only this one and those in it.
Public Function NextToPaint(ByVal Within As WinData) As WinData
    Dim k As WinData, found As WinData, clear As Boolean
    If Not Within Is Root Then
        If Not Within.IsShown And Not Within.IsAlone Then Exit Function
        If Within.DirtyFrame Then Set NextToPaint = Within: Exit Function
        If Not ToPaint(Within) Is Nothing Then Set NextToPaint = Within: Exit Function
    End If
    Set k = Within.FirstKid
    Do Until k Is Nothing
        If (k.ExStyle And 32) <> 0 And Not Within Is Root Then
            clear = True
        Else
            Set found = NextToPaint(k)
            If Not found Is Nothing Then Set NextToPaint = found: Exit Function
        End If
        Set k = k.NextKid
    Loop
    If Not clear Then Exit Function
    ' (WS_EX_TRANSPARENT: after all the others, the one in front last)
    Set k = Within.FirstKid
    Do Until k Is Nothing
        If (k.ExStyle And 32) <> 0 Then
            Set found = NextToPaint(k)
            If Not found Is Nothing Then Set NextToPaint = found
        End If
        Set k = k.NextKid
    Loop
End Function

' The window of the program that is at a place on the screen: enabled, shown. Nothing when there is none.
Public Function WindowAt(ByVal X As Long, ByVal Y As Long, ByVal Top As WinData) As WinData
    Dim k As WinData, hx As Long, hy As Long
    If Top Is Nothing Then
        Set k = Root.FirstKid
        Do Until k Is Nothing
            If k.IsMapped And (k.ExStyle And 32) = 0 Then                 ' (WS_EX_TRANSPARENT)
                hx = 0: hy = 0
                If k.Host = 0 Then
                    If IsOver(k, X, Y) Then Set Top = k: Exit Do
                ElseIf HostPlace(k, hx, hy) Then
                    If IsOver(k, X - hx, Y - hy) Then Set Top = k: Exit Do
                End If
            End If
            Set k = k.NextKid
        Loop
        If Top Is Nothing Then Exit Function
        X = X - hx: Y = Y - hy
    Else
        If Top.Host <> 0 Then HostPlace Top, hx, hy: X = X - hx: Y = Y - hy
        If Not IsOver(Top, X, Y) Then Exit Function
    End If
    Set WindowAt = Top
    If (Top.Style And &H8000000) <> 0 Then Exit Function
    X = X - Top.X - Top.InLeft: Y = Y - Top.Y - Top.InTop
    Set k = KidAt(Top, X, Y)
    If Not k Is Nothing Then Set WindowAt = k
End Function

' What is at X, Y of the client area of w: what is in a window comes before that itself.
Private Function KidAt(ByVal w As WinData, ByVal X As Long, ByVal Y As Long) As WinData
    Dim k As WinData
    If X < 0 Or Y < 0 Or X >= w.ClientW Or Y >= w.ClientH Then Exit Function
    Set k = w.FirstKid
    Do Until k Is Nothing
        If (k.Style And &H18000000) = &H10000000 Then
            If IsOver(k, X, Y) Then
                Set KidAt = KidAt(k, X - k.X - k.InLeft, Y - k.Y - k.InTop)
                If Not KidAt Is Nothing Then Exit Function
                ' (a window may say that it is not there for the mouse: a Frame, a label)
                If SendTo(k, 132, 0, PlaceParam(k, X, Y)) <> -1 Then Set KidAt = k: Exit Function
            End If
        End If
        Set k = k.NextKid
    Loop
End Function

Private Function IsOver(ByVal w As WinData, ByVal X As Long, ByVal Y As Long) As Boolean
    IsOver = X >= w.X + w.OutLeft And Y >= w.Y + w.OutTop And X < w.X + w.W - w.OutRight And Y < w.Y + w.H - w.OutBottom
    If IsOver Then If Not w.Shape Is Nothing Then IsOver = w.Shape.Has(X - w.X, Y - w.Y)
End Function

' X, Y in the parent of w as the place on the screen for a message.
Private Function PlaceParam(ByVal w As WinData, ByVal X As Long, ByVal Y As Long) As LongLong
    Dim px As Long, py As Long
    ClientPlace WinOf(w.Parent), px, py
    PlaceParam = TwoWords(px + X, py + Y)
End Function

Public Function TwoWords(ByVal Low As Long, ByVal High As Long) As LongLong
    TwoWords = (Low And 65535) Or (CLngLng(High And 65535) * 65536)
End Function

' SendMessage to a window that is known.
Public Function SendTo(ByVal w As WinData, ByVal Msg As Long, ByVal A As LongLong, ByVal B As LongLong) As LongLong
    If w.Proc <> 0 Then SendTo = CallProc(w.Proc, w.Handle, Msg, A, B)
End Function

Public Function CallProc(ByVal Proc As LongLong, ByVal hWnd As LongLong, ByVal Msg As Long, ByVal A As LongLong, ByVal B As LongLong) As LongLong
    Dim r As LongLong
    Asm Uses rbx
        mov rax, Proc
        mov rdi, hWnd
        mov esi, Msg
        mov rdx, A
        mov rcx, B
        mov rbx, rsp
        and rsp, -16
        call rax
        mov rsp, rbx
        mov r, rax
    End Asm
    CallProc = r
End Function
