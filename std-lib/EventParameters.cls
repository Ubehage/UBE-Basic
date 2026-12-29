VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EventParameters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The parameters of an event (EventInfo.cls): by number from 0 or by name.
Option Explicit

Private mAll As Collection

Friend Sub Start(ByVal Names As String, ByVal List As LongLong)
    Dim nm As Variant, p As EventParameter, k As Long
    Set mAll = New Collection
    If Names = "" Then Exit Sub
    For Each nm In Split(Names, "|")
        Set p = New EventParameter
        p.Start nm, MemLongLong(List + 8 * k)
        mAll.Add p
        k = k + 1
    Next
End Sub

Friend Sub Finish()
    Dim p As EventParameter
    For Each p In mAll
        p.Finish
    Next
End Sub

Public Property Get Item(ByVal Index As Variant) As EventParameter
Attribute Item.VB_UserMemId = 0
    Dim p As EventParameter, i As Long
    If VarType(Index) = vbString Then
        For Each p In mAll
            If StrComp(p.Name, Index, vbTextCompare) = 0 Then Set Item = p: Exit Property
        Next
        RaiseNumber 9
    End If
    i = Index
    If i < 0 Or i >= mAll.Count Then RaiseNumber 9
    Set Item = mAll(i + 1)
End Property

Public Property Get Count() As Long
    Count = mAll.Count
End Property

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(mAll)
End Function
