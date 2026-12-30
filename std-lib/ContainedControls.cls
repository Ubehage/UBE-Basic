VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContainedControls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "All"
' The controls that the form has put on a UserControl with ControlContainer (vb6-lang/23-components.md "ContainedControls"): by number from 0, the
' topmost first: those with a window, then those without one.
Option Explicit

Private mOf As UserControl

Friend Sub Start(ByVal Of As UserControl)
    Set mOf = Of
End Sub

Private Function All() As Collection
    Dim c As Control, o As Control, e As VBControlExtender, items As Collection, plain As Collection, h As LongLong, k As Long
    Set All = New Collection
    Set plain = New Collection
    Set items = New Collection
    Set e = mOf.Around
    For Each c In FormObject(e.FormAddress).Items
        If c.BoxAddress <> ObjPtr(e) Then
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
    h = Win32.GetWindow(e.Handle, 5)                              ' GW_CHILD
    Do While h <> 0 And items.Count > 0
        For k = 1 To items.Count
            Set c = items(k)
            If c.Handle = h Then All.Add c: items.Remove k: Exit For
        Next
        h = Win32.GetWindow(h, 2)                                 ' GW_HWNDNEXT
    Loop
    For Each c In plain
        All.Add c
    Next
End Function

Public Property Get Item(ByVal Index As Long) As Object
Attribute Item.VB_UserMemId = 0
    Dim list As Collection
    Set list = All()
    If Index < 0 Or Index >= list.Count Then RaiseNumber 381
    Set Item = list(Index + 1)
End Property

Public Property Get Count() As Long
    Count = All().Count
End Property

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(All())
End Function
