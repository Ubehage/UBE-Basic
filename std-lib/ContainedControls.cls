VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContainedControls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The controls that the form has put on a UserControl with ControlContainer (vb6-lang/23-components.md "ContainedControls"): by number from 0, the
' topmost first: those with a window, then those without one.
Option Explicit

Private mOf As UserControl

Friend Sub Start(ByVal Of As UserControl)
    Set mOf = Of
End Sub

Private Function All() As Collection
    Set All = ControlsOn(mOf.Around)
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
