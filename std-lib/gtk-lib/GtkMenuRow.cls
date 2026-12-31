VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkMenuRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The titles of a menu bar, or the items of a menu, in their order, and GTK's model of them (a GMenu). Without items that count as lines: a line begins
' another section.
Option Explicit

Public IsStale As Boolean         ' the model does not have the last changes yet
Private mModel As LongLong
Private mList() As LongLong       ' the GtkMenus
Private mCount As Long
Private mBold As LongLong         ' the item that PopupMenu shows bold (DefaultMenu), or 0
Private mParts() As LongLong      ' the sections after the first line
Private mPartCount As Long

Public Sub Start()
    mModel = g_menu_new()
    ReDim mList(0 To 7)
    ReDim mParts(0 To 3)
End Sub

Private Sub Class_Terminate()
    If mModel = 0 Then Exit Sub
    Clear
    g_object_unref mModel
End Sub

' (GTK keeps a model that is under another one for ever: so at least it is empty.)
Private Sub Clear()
    Dim i As Long
    g_menu_remove_all mModel
    For i = 0 To mPartCount - 1
        g_menu_remove_all mParts(i)
        g_object_unref mParts(i)
    Next
    mPartCount = 0
End Sub

Private Sub EndPart(ByVal Part As LongLong)
    If Part = mModel Then Exit Sub
    If mPartCount > UBound(mParts) Then ReDim Preserve mParts(0 To mPartCount * 2)
    mParts(mPartCount) = Part
    mPartCount = mPartCount + 1
End Sub

Public Property Get Model() As LongLong
    Model = mModel
End Property

Public Property Get Count() As Long
    Count = mCount
End Property

Friend Property Set DefaultItem(ByVal NewItem As GtkMenu)
    If ObjPtr(NewItem) = mBold Then Exit Property
    mBold = ObjPtr(NewItem)
    IsStale = True
End Property

Private Function Item(ByVal I As Long) As GtkMenu
    Set Item = GtkControlAt(mList(I))
End Function

' The visible item number I; Rows: only those with items of their own count.
Friend Function Seen(ByVal I As Long, ByVal Rows As Boolean) As GtkMenu
    Dim k As Long, m As GtkMenu
    For k = 0 To mCount - 1
        Set m = Item(k)
        If m.OwnShown Then
            If Not (Rows And m.Row Is Nothing) Then
                If I = 0 Then Set Seen = m: Exit Function
                I = I - 1
            End If
        End If
    Next
End Function

' An element that Load makes stands after those of its array with a lower index, everything else at the end.
Friend Sub Add(ByVal NewItem As GtkMenu)
    Dim i As Long, at As Long, c As GtkMenu
    at = mCount
    If NewItem.ByCode Then
        For i = 0 To mCount - 1
            Set c = Item(i)
            If c.ElementIndex >= 0 And c.OwnName = NewItem.OwnName Then
                If c.ElementIndex < NewItem.ElementIndex Then at = i + 1 Else If at = mCount Then at = i
            End If
        Next
    End If
    If mCount > UBound(mList) Then ReDim Preserve mList(0 To mCount * 2)
    For i = mCount To at + 1 Step -1
        mList(i) = mList(i - 1)
    Next
    mList(at) = ObjPtr(NewItem)
    mCount = mCount + 1
    IsStale = True
End Sub

Friend Sub Drop(ByVal Gone As GtkMenu)
    Dim i As Long, k As Long
    For i = 0 To mCount - 1
        If mList(i) <> ObjPtr(Gone) Then mList(k) = mList(i): k = k + 1
    Next
    mCount = k
    IsStale = True
End Sub

' The model gets what the program has now. Actions: where the items' actions are; IsTop: titles of a bar. (What stands before the first line needs no section.)
Friend Sub Fill(ByVal Actions As LongLong, ByVal IsTop As Boolean)
    Dim i As Long, m As GtkMenu, part As LongLong, t As LongLong, open1 As Boolean
    IsStale = False
    Clear
    part = mModel
    For i = 0 To mCount - 1
        Set m = Item(i)
        If m.OwnShown Then
            If m.IsBar And Not IsTop Then
                If open1 And part <> mModel Then g_menu_append_section mModel, 0, part
                EndPart part
                part = g_menu_new()
                open1 = False
            Else
                If m.Row Is Nothing And Not IsTop Then
                    PutAction Actions, m
                    If ObjPtr(m) = mBold Then
                        t = g_menu_item_new(U("<b>" & Replace(Replace(Underlined(m.Caption), "&", "&amp;"), "<", "&lt;") & "</b>"), U("ube.m" & m.Id))
                        g_menu_item_set_attribute_value t, U("use-markup"), g_variant_new_string(U("yes"))
                    Else
                        t = g_menu_item_new(U(Underlined(m.Caption) & ""), U("ube.m" & m.Id))
                    End If
                    If m.KeysNow <> 0 Then g_menu_item_set_attribute_value t, U("accel"), g_variant_new_string(U(m.KeysText()))
                Else
                    t = g_menu_item_new(U(Underlined(m.Caption) & ""), 0)
                    g_menu_item_set_submenu t, m.RowNow().Model
                End If
                g_menu_append_item part, t
                g_object_unref t
                open1 = True
            End If
        End If
    Next
    If open1 And part <> mModel Then g_menu_append_section mModel, 0, part
    EndPart part
End Sub

' What an item does and how it is. (Only a checked one has a state: GTK would show an empty box for the others.)
Private Sub PutAction(ByVal Actions As LongLong, ByVal M As GtkMenu)
    Dim a As LongLong
    If M.IsChecked Then
        a = g_simple_action_new_stateful(U("m" & M.Id), 0, g_variant_new_boolean(1))
    Else
        a = g_simple_action_new(U("m" & M.Id), 0)
    End If
    g_simple_action_set_enabled a, -CLng(M.IsOn)
    Listen a, "activate", ObjPtr(M), sgActivated, 1
    g_action_map_add_action Actions, a
    g_object_unref a
End Sub
