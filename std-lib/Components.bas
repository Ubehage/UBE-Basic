Attribute VB_Name = "Components"
' What only programs with UserControls need (compiler/DESIGN.md "UserControls"): the others reach it through Runtime.MakeInside and
' FormData.ControlProc, which the first UserControl sets.
Option Explicit

' Something inside the UserControl that the VBControlExtender at Address stands for is wanted, and its form is not loaded.
Public Function InsideNeeded(ByVal Address As LongLong, ByVal Unused As LongLong) As Long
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

' The controls of F, only those on the one at Box (0: all).
Private Sub TellAll(ByVal F As Form, ByVal Box As LongLong, ByVal Name As String)
    Dim c As Control, k As Long
    For k = 1 To F.Items.Count
        If k > F.Items.Count Then Exit For
        Set c = F.Items.At(k)
        If Box = 0 Or c.BoxAddress = Box Then c.AmbientChanged Name
    Next
End Sub

' What stands on Box, the topmost first: the controls with a window, then those without one.
Public Function ControlsOn(ByVal Box As Control) As Collection
    Dim c As Control, o As Control, items As Collection, plain As Collection, h As LongLong, k As Long
    Set ControlsOn = New Collection
    Set plain = New Collection
    Set items = New Collection
    For Each c In FormObject(Box.FormAddress).Items
        If c.BoxAddress <> ObjPtr(Box) Then
        ElseIf c.Handle <> 0 Then
            items.Add c
        Else
            ' (of the same layer the first one is on top)
            For k = 1 To plain.Count
                Set o = plain(k)
                If o.Layer < c.Layer Then Exit For
            Next
            If k > plain.Count Then plain.Add c Else plain.Add c, , k
        End If
    Next
    h = Win32.GetWindow(Box.Handle, 5)                              ' GW_CHILD
    Do While h <> 0 And items.Count > 0
        For k = 1 To items.Count
            Set c = items(k)
            If c.Handle = h Then ControlsOn.Add c: items.Remove k: Exit For
        Next
        h = Win32.GetWindow(h, 2)                                 ' GW_HWNDNEXT
    Loop
    For Each c In plain
        ControlsOn.Add c
    Next
End Function

' Box, a UserControl or a container on one, is about to end: the UserControls that stand on it end before it does, the topmost first.
Public Sub CloseContents(ByVal Box As Control)
    Dim c As Control
    If Box.Handle = 0 Then Exit Sub
    If Not Box.IsContainer Then Exit Sub
    For Each c In ControlsOn(Box)
        If Not TypeOf c Is VBControlExtender Then CloseContents c
        c.Closing
    Next
End Sub
