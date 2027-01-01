VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FormTree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The head of a form's file as a tree: read from the text, changed by the designer, written as text again (ide/DESIGN.md "The designer").
Option Explicit

Public Front As String              ' VERSION and the Object lines
Public Root As FormItem             ' the form
Public Back As String               ' the Attribute lines
Public LineEnd As String

' An item and those on it know each other: without this they would stay in memory for ever.
Private Sub Class_Terminate()
    If Not Root Is Nothing Then LetGo Root
End Sub

' (one that stands in another tree now knows that one)
Private Sub LetGo(ByVal It As FormItem)
    Dim c As FormItem
    For Each c In It.Kids
        If c.Parent Is It Then LetGo c: Set c.Parent = Nothing
    Next
End Sub

' "" or why the head cannot be shown in the designer.
Public Function Take(ByVal Head As String) As String
    Dim a As Long, e As Long, n As Long, s As String, w As String, at As FormItem, it As FormItem, block As String, blockName As String, depth As Long, inFront As Boolean, p As Long, no As Long
    Set Root = Nothing
    Front = "": Back = ""
    LineEnd = vbCrLf
    If InStr(Head, vbCrLf) = 0 And InStr(Head, vbLf) > 0 Then LineEnd = vbLf
    a = 1: n = Len(Head)
    inFront = True
    Do While a <= n
        e = InStr(a, Head, vbLf)
        If e = 0 Then e = n
        s = Mid$(Head, a, e - a + 1)
        a = e + 1
        no = no + 1
        w = LCase$(Trim$(Replace(Replace(Replace(s, vbCr, ""), vbLf, ""), vbTab, " ")))
        If depth > 0 Then
            block = block & LTrim1(s, at)
            If Left$(w, 14) = "beginproperty " Then depth = depth + 1
            If w = "endproperty" Then depth = depth - 1: If depth = 0 Then at.AddRaw blockName, block
        ElseIf at Is Nothing And Left$(w, 6) = "begin " And inFront Then
            Set at = NewItem(s, Nothing)
            Set Root = at
            inFront = False
        ElseIf at Is Nothing Then
            If inFront Then Front = Front & s Else Back = Back & s
        ElseIf Left$(w, 6) = "begin " Then
            Set it = NewItem(s, at)
            at.Kids.Add it
            Set at = it
        ElseIf w = "end" Then
            Set at = at.Parent
        ElseIf Left$(w, 14) = "beginproperty " Then
            depth = 1
            blockName = Trim$(Mid$(w, 15))
            If InStr(blockName, " ") > 0 Then blockName = Left$(blockName, InStr(blockName, " ") - 1)
            block = LTrim1(s, at)
        ElseIf w = "" Then
        Else
            p = InStr(w, "=")
            If p < 2 Then Take = "line " & no & " is not one that a form's file has: " & Trim$(Replace(s, vbCr, "")): Exit Function
            at.AddRaw Trim$(Left$(w, p - 1)), LTrim1(s, at)
        End If
    Loop
    If Root Is Nothing Then Take = "it has no form": Exit Function
    If Not at Is Nothing Or depth > 0 Then Take = "a Begin has no End"
End Function

' The line without the indentation that an item so deep gives it; what is more stays.
Private Function LTrim1(ByVal Line As String, ByVal At As FormItem) As String
    Dim k As Long, n As Long
    n = 3 * (DepthOf(At) + 1)
    For k = 1 To n
        If Mid$(Line, k, 1) <> " " Then Exit For
    Next
    LTrim1 = Mid$(Line, k)
End Function

Private Function DepthOf(ByVal At As FormItem) As Long
    Do Until At.Parent Is Nothing
        DepthOf = DepthOf + 1
        Set At = At.Parent
    Loop
End Function

Private Function NewItem(ByVal Line As String, ByVal Parent As FormItem) As FormItem
    Dim s As String, p As Long
    Set NewItem = New FormItem
    Set NewItem.Parent = Parent
    s = LTrim$(Mid$(LTrim$(Replace(Replace(Replace(Line, vbCr, ""), vbLf, ""), vbTab, " ")), 6))
    p = InStr(s, " ")
    If p = 0 Then NewItem.Class = s: Exit Function
    NewItem.Class = Left$(s, p - 1)
    s = LTrim$(Mid$(s, p + 1))
    p = InStr(s & " ", " ")
    NewItem.Name = Left$(s, p - 1)
    NewItem.Tail = Mid$(s, p)
End Function

Public Function Text() As String
    Dim out As TextBuilder
    Set out = New TextBuilder
    out.Append Front
    WriteItem out, Root, ""
    out.Append Back
    Text = out.ToText()
End Function

Private Sub WriteItem(ByVal Out As TextBuilder, ByVal It As FormItem, ByVal Indent As String)
    Dim k As Long, w() As String, i As Long, c As FormItem
    Out.Append Indent & "Begin " & It.Class & " " & It.Name & It.Tail & LineEnd
    For k = 0 To It.Count - 1
        If LCase$(Left$(It.Raw(k), 14)) = "beginproperty " Then
            w = Split(It.Raw(k), vbLf)
            For i = 0 To UBound(w) - 1
                Out.Append Indent & "   " & w(i) & vbLf
            Next
        Else
            Out.Append Indent & "   " & It.Raw(k)
        End If
    Next
    For Each c In It.Kids
        WriteItem Out, c, Indent & "   "
    Next
    Out.Append Indent & "End" & LineEnd
End Sub

' The lines of a control with all that is on it, as they stand on a form.
Public Function TextOf(ByVal It As FormItem) As String
    Dim out As TextBuilder
    Set out = New TextBuilder
    WriteItem out, It, ""
    TextOf = out.ToText()
End Function

' The form's name in the line Attribute VB_Name.
Public Sub PutName(ByVal OldName As String, ByVal NewName As String)
    Back = Replace(Back, "Attribute VB_Name = """ & OldName & """", "Attribute VB_Name = """ & NewName & """", , , vbTextCompare)
End Sub

' All of them: the form, then each one with what is on it.
Public Function All() As Collection
    Set All = New Collection
    AddAll All, Root
End Function

Private Sub AddAll(ByVal To1 As Collection, ByVal It As FormItem)
    Dim c As FormItem
    To1.Add It
    For Each c In It.Kids
        AddAll To1, c
    Next
End Sub

' The control Name, or Name(3); Nothing: there is none.
Public Function Named(ByVal FullName As String) As FormItem
    Dim it As FormItem
    For Each it In All()
        If LCase$(it.FullName) = LCase$(FullName) Then Set Named = it: Exit Function
    Next
End Function

' A new control in front of the others of its layer.
Public Sub PutInFront(ByVal It As FormItem, ByVal Box As FormItem)
    Dim k As Long
    Set It.Parent = Box
    For k = 1 To Box.Kids.Count
        If LayerOf(Box.Kids(k)) >= LayerOf(It) Then Box.Kids.Add It, , k: Exit Sub
    Next
    Box.Kids.Add It
End Sub

Public Sub PutAtBack(ByVal It As FormItem, ByVal Box As FormItem)
    Dim k As Long
    Set It.Parent = Box
    For k = Box.Kids.Count To 1 Step -1
        If LayerOf(Box.Kids(k)) <= LayerOf(It) Then Box.Kids.Add It, , , k: Exit Sub
    Next
    If Box.Kids.Count = 0 Then Box.Kids.Add It Else Box.Kids.Add It, , 1
End Sub

' 0: it has a window, 1: it is drawn on what it stands on, 2: a menu.
Public Function LayerOf(ByVal It As FormItem) As Long
    If LCase$(It.OwnClass1) = "menu" Then LayerOf = 2 Else If IsLight(It.OwnClass1) Then LayerOf = 1
End Function

Public Sub Drop(ByVal It As FormItem)
    Dim k As Long
    For k = 1 To It.Parent.Kids.Count
        If It.Parent.Kids(k) Is It Then It.Parent.Kids.Remove k: Exit Sub
    Next
End Sub
