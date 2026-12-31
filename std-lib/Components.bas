Attribute VB_Name = "Components"
' What only programs with UserControls need (compiler/DESIGN.md "UserControls"): the others reach it through Runtime.MakeInside and
' FormData.ControlProc, which the first UserControl sets.
Option Explicit
Private PerFormThread mLeaving() As UserControl         ' KeepLeaving
Private PerFormThread mLeavingWindow() As LongLong
Private PerFormThread mLeavingCount As Long

' Something inside the UserControl that the VBControlExtender at Address stands for is wanted, and its form is not loaded.
Public Function InsideNeeded(ByVal Block As LongLong, ByVal Address As LongLong, ByVal Unused As LongLong) As Long
    ControlAt(Address).Ready
End Function

' ObjectEvent, after RaiseEvent in the UserControl that the object at Outer stands for (0: none yet). Name and Names (of the parameters, with "|"
' between) are Strings of the program, List is what EventParameters.Start takes (CodeGen.GenRaise).
Public Sub TellObjectEvent(ByVal Outer As LongLong, ByVal Name As LongLong, ByVal Names As LongLong, ByVal List As LongLong)
    Dim e As VBControlExtender, i As EventInfo
    If Outer = 0 Then Exit Sub
    Set e = ControlAt(Outer)
    Set i = New EventInfo
    i.Start StrTake(StrCopy(Name)), StrTake(StrCopy(Names)), List
    e.RaiseObject i
    i.Finish
End Sub

' What the ambient properties of others come from has changed (Visual.Tell): the form or control at Address.
Public Function ControlMessage(ByVal Address As LongPtr, ByVal Msg As Long, ByVal What As LongPtr, ByVal Unused As LongPtr) As LongPtr
    Dim v As Visual, f As Form, c As Control, name As String, k As Long, all As Collection
    If ProjectCarried Then If Msg = 2 Then LeavingGone: Exit Function
    Set v = VisualAt(Address)
    Set f = v.FormOf()
    If f Is Nothing Then Exit Function
    If f.IsMaking Then Exit Function
    name = Choose(What, "BackColor", "ForeColor", "Font", "ScaleUnits", "RightToLeft")
    If What = 4 And f Is v Then
        ' (what stands on a UserControl belongs to the form)
        Set c = f.Host()
        If Not c Is Nothing Then Address = ObjPtr(c): Set f = c.FormOf(): If f Is Nothing Then Exit Function
        If Not c Is Nothing Then TellAll v.FormOf(), ObjPtr(v), name
        TellAll f, Address, name
    ElseIf What = 4 Then
        TellAll f, Address, name
    ElseIf f Is v Then
        TellAll f, 0, name
    End If
End Function

' The UserControl C is let go before its window, HWnd (or that of its form, when it has none), and another thread still has it. When that lets it go
' too, it must not end while messages still come to the window: they would find an object without a count, and it would end twice. So the
' thread of the windows has it until then.
Public Sub KeepLeaving(ByVal C As UserControl, ByVal HWnd As LongLong)
    Dim p As LongLong
    p = ObjPtr(C)
    If MemLongLong(p - MemLongLong(MemLongLong(p) - 8) + 8) = 2 Then Exit Sub        ' (only the caller and this procedure have it)
    mLeavingCount = mLeavingCount + 1
    ReDim Preserve mLeaving(1 To mLeavingCount)
    ReDim Preserve mLeavingWindow(1 To mLeavingCount)
    Set mLeaving(mLeavingCount) = C
    mLeavingWindow(mLeavingCount) = HWnd
End Sub

' Windows are gone: so are the UserControls that waited for that.
Public Sub LeavingGone()
    Dim i As Long, c As UserControl
    i = 1
    Do While i <= mLeavingCount
        If Win32.IsWindow(mLeavingWindow(i)) = 0 Then
            Set c = mLeaving(i)
            Set mLeaving(i) = mLeaving(mLeavingCount)
            mLeavingWindow(i) = mLeavingWindow(mLeavingCount)
            Set mLeaving(mLeavingCount) = Nothing
            mLeavingCount = mLeavingCount - 1
            If c.IsLoaded Then c.TearDown                        ' (it had no window that told it)
            Set c = Nothing                                      ' (its end may close more)
            i = 1
        Else
            i = i + 1
        End If
    Loop
End Sub

' The controls of F, only those on the one at Box (0: all).
Private Sub TellAll(ByVal F As Form, ByVal Box As LongLong, ByVal Name As String)
    Dim c As Control, k As Long
    For k = 1 To F.Items.Count
        If k > F.Items.Count Then Exit For
        Set c = F.Items.At(k)
        If Box = 0 Or c.BoxAddress = Box Then c.AmbientChanged Name
    Next
End Sub

' Box, a UserControl or a container on one, is about to end: the UserControls that stand on it end before it does, the topmost first.
Public Sub CloseContents(ByVal Box As Control)
    Dim c As Control, all() As Control, h As LongLong, n As Long, i As Long
    If Box.Handle = 0 Then Exit Sub
    If Not Box.IsContainer Then Exit Sub
    h = Win32.GetWindow(Box.Handle, 5)                            ' GW_CHILD
    Do While h <> 0
        For Each c In FormObject(Box.FormAddress).Items
            If c.Handle = h Then
                n = n + 1
                ReDim Preserve all(1 To n)
                Set all(n) = c
            End If
        Next
        h = Win32.GetWindow(h, 2)                                 ' GW_HWNDNEXT
    Loop
    For i = 1 To n
        If Not TypeOf all(i) Is VBControlExtender Then CloseContents all(i)
        all(i).Closing
    Next
End Sub
