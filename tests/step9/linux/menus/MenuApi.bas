Attribute VB_Name = "MenuApi"
' The same random calls to Windows' menu functions and to those of MenuBars, compared after each: the answer and all that is in the menus.
Option Explicit
Private Declare Function GetSubMenu Lib "user32" (ByVal M As LongPtr, ByVal At As Long) As LongPtr
Private Declare Function GetMenuState Lib "user32" (ByVal M As LongPtr, ByVal Id As Long, ByVal F As Long) As Long
Private Declare Function GetMenuItemInfoW Lib "user32" (ByVal M As LongPtr, ByVal Id As Long, ByVal P As Long, ByVal I As LongPtr) As Long
Private Declare Function EnableMenuItem Lib "user32" (ByVal M As LongPtr, ByVal Id As Long, ByVal F As Long) As Long
Private Declare Function CheckMenuItem Lib "user32" (ByVal M As LongPtr, ByVal Id As Long, ByVal F As Long) As Long
Private Declare Function IsMenu Lib "user32" (ByVal M As LongPtr) As Long
Private mM(0 To 1, 0 To 4) As LongLong
Private mSeed As Long

Private Function Pick(ByVal N As Long) As Long
    mSeed = (mSeed * 1103515^ + 12345) And &H7FFFFFFF
    Pick = (mSeed \ 65536) Mod N
End Function

Private Function Index(ByVal Side As Long, ByVal H As LongLong) As String
    Dim i As Long
    If H = 0 Then Index = "-": Exit Function
    For i = 0 To 4
        If mM(Side, i) = H Then Index = "m" & i: Exit Function
    Next
    Index = "?" 
End Function

Private Function Dump(ByVal Side As Long) As String
    Dim m As Long, i As Long, n As Long, s As String, h As LongLong, d(0 To 9) As LongLong, b As String, r As Long, k As Long, room As Long
    For m = 0 To 4
        h = mM(Side, m)
        If Side = 0 Then n = Win32.GetMenuItemCount(h) Else n = MenuBars.GetMenuItemCount(h)
        s = s & "[" & m & ":" & n
        For i = 0 To n
            If Side = 0 Then
                s = s & " (" & Index(0, GetSubMenu(h, i)) & " " & Hex$(GetMenuState(h, i, 1024))
            Else
                s = s & " (" & Index(1, MenuBars.GetSubMenu(h, i)) & " " & Hex$(MenuBars.GetMenuState(h, i, 1024))
            End If
            For k = 1 To 2
                b = String$(20, "#")
                Erase d
                MemLong(VarPtr(d(0))) = 80
                room = IIf(k = 1, 20, 2 + i Mod 3)
                MemLong(VarPtr(d(0)) + 4) = IIf(k = 1, &H1EF, &H57)
                If k = 2 Then MemLong(VarPtr(d(0)) + 4) = &H17
                d(7) = StrPtr(b): MemLong(VarPtr(d(8))) = room
                If Side = 0 Then r = GetMenuItemInfoW(h, i, 1, VarPtr(d(0))) Else r = MenuBars.GetMenuItemInfoW(h, i, 1, VarPtr(d(0)))
                s = s & " " & r & " " & Hex$(d(1)) & " " & Hex$(d(2)) & " " & Index(Side, d(3)) & " " & Hex$(d(4)) & " " & Hex$(d(5)) & " " & Hex$(d(6)) & " " & IIf(d(7) = 0, "null", d(7) - StrPtr(b)) & " " & _
                    MemLong(VarPtr(d(8))) & " " & Hex$(d(9)) & " " & Replace(b, vbNullChar, "0")
            Next
            s = s & ")"
        Next
        s = s & "]" & vbLf
    Next
    Dump = s
End Function

Private Function Do1(ByVal Side As Long, ByVal What As Long, ByVal M As Long, ByVal Item As Long, ByVal ByPos As Long, ByVal A As Long, ByVal B As Long, ByVal Under As Long, _
        ByVal T As String, ByVal Mask As Long) As String
    Dim h As LongLong, d(0 To 9) As LongLong, r As Long, p As LongLong
    h = mM(Side, M)
    p = VarPtr(d(0))
    MemLong(p) = 80: MemLong(p + 4) = Mask: MemLong(p + 8) = A: MemLong(p + 12) = B: MemLong(p + 16) = 1 + Item Mod 9
    If Under >= 0 Then d(3) = mM(Side, Under)
    d(6) = B * 77: d(7) = StrPtr(T)
    Select Case What
    Case 0, 1, 2, 3: If Side = 0 Then r = Win32.InsertMenuItemW(h, Item, ByPos, p) Else r = MenuBars.InsertMenuItemW(h, Item, ByPos, p)
    Case 4, 5: If Side = 0 Then r = Win32.SetMenuItemInfoW(h, Item, ByPos, p) Else r = MenuBars.SetMenuItemInfoW(h, Item, ByPos, p)
    Case 6: If Side = 0 Then r = Win32.RemoveMenu(h, Item, ByPos * 1024) Else r = MenuBars.RemoveMenu(h, Item, ByPos * 1024)
    Case 7: If Side = 0 Then r = EnableMenuItem(h, Item, ByPos * 1024 + (B And 3)) Else r = MenuBars.EnableMenuItem(h, Item, ByPos * 1024 + (B And 3))
    Case 8: If Side = 0 Then r = CheckMenuItem(h, Item, ByPos * 1024 + (B And 8)) Else r = MenuBars.CheckMenuItem(h, Item, ByPos * 1024 + (B And 8))
    Case 9: If Side = 0 Then r = Win32.SetMenuDefaultItem(h, Item - 2, ByPos) Else r = MenuBars.SetMenuDefaultItem(h, Item - 2, ByPos)
    Case 10: If Side = 0 Then r = GetMenuState(h, Item, 0) Else r = MenuBars.GetMenuState(h, Item, 0)
    End Select
    Do1 = CStr(r)
End Function

Public Function ApiRun(ByVal Seed As Long) As Boolean
    Dim i As Long, k As Long, a As String, b As String, what As Long, used(0 To 4) As Boolean, m As Long, item As Long, pos As Long, fl As Long, st As Long, un As Long, t As String, mask As Long, log As String, s As String
    mSeed = Seed * 7919 + 5
    For i = 0 To 4: mM(0, i) = Win32.CreatePopupMenu(): mM(1, i) = MenuBars.CreatePopupMenu(): Next
    For k = 1 To 40
        what = Pick(11): m = Pick(4): item = Pick(10): pos = Pick(2)
        fl = Choose(1 + Pick(7), 0, 0, 0, &H800, &H200, &H20, &H40)
        st = Choose(1 + Pick(7), 0, 0, 3, 8, 3, 11, 0)
        un = -1: If Pick(4) = 0 And pos = 1 And Not used(m + 1) Then un = m + 1: used(m + 1) = True
        t = Choose(1 + Pick(4), "&Open", "", "Long^x", "Q")
        mask = Choose(1 + Pick(6), &H147, &H147, &H57, 2 + 64, 1 + 32, &H100 + 4)
        If mask = &H57 Then mask = &H17
        s = what & " m" & m & " " & item & " pos" & pos & " fl" & Hex$(fl) & " st" & Hex$(st) & " un" & un & " '" & t & "' " & Hex$(mask)
        log = log & s & vbCrLf
        a = Do1(0, what, m, item, pos, fl, st, un, t, mask)
        b = Do1(1, what, m, item, pos, fl, st, un, t, mask)
        If a <> b Then MenuBench.Say "seed " & Seed & " answer " & a & " / " & b & vbCrLf & log & Dump(0): Exit Function
        a = Dump(0): b = Dump(1)
        If a <> b Then MenuBench.Say "seed " & Seed & " differs" & vbCrLf & log & "W " & a & "U " & b: Exit Function
    Next
    For i = 0 To 4
        a = Win32.DestroyMenu(mM(0, i)) & " " & IsMenu(mM(0, 4)) & " " & Win32.GetMenuItemCount(mM(0, 1))
        b = MenuBars.DestroyMenu(mM(1, i)) & " " & IIf(MenuBars.GetMenuItemCount(mM(1, 4)) >= 0, 1, 0) & " " & MenuBars.GetMenuItemCount(mM(1, 1))
        If a <> b Then MenuBench.Say "seed " & Seed & " destroy " & a & " / " & b & vbCrLf & log: Exit Function
    Next
    ApiRun = True
End Function
