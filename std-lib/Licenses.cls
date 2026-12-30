VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Licenses"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The license keys of controls that Controls.Add may make (vb6-lang/23-components.md "Licenses").
Option Explicit

Private mAll As Collection

Private Function All() As Collection
    If mAll Is Nothing Then Set mAll = New Collection
    Set All = mAll
End Function

' Gives the key. (The program's own controls need none.)
Public Function Add(ByVal ProgID As String, Optional ByVal LicenseKey As Variant) As String
    Dim key As String, there As Boolean, i As LicenseInfo
    If Find(ProgID) > 0 Then Err.Raise 732, , "The control '" & ProgID & "' already exists in the Licenses collection."
    If Not IsMissing(LicenseKey) Then key = LicenseKey
    If KeyIsInProgram(ProgID) Then Err.Raise 733, , "The control '" & ProgID & "' cannot be added to the Licenses collection, because it is " & _
        "already referenced by the project.  It is not necessary to add controls that are referenced by the project."
    ' (as VB6: whether the key is right shows when the control is made)
    there = SysComKey(ProgID, key)
    If Not there Then Err.Raise 711, , "Invalid class string." & vbCrLf & "Looking for object with ProgID: " & ProgID
    If key = "" Then Err.Raise 734, , "The control '" & ProgID & "' cannot be added to the Licenses collection, because it does not have a " & _
        "license string.  It is not necessary to add controls that are not licensed."
    Set i = New LicenseInfo
    i.Start ProgID, key
    All.Add i
    Add = key
End Function

Private Function Find(ByVal ProgID As String) As Long
    Dim i As LicenseInfo, k As Long
    For Each i In All
        k = k + 1
        If StrComp(i.ProgId, ProgID, vbTextCompare) = 0 Then Find = k: Exit Function
    Next
End Function

' The key for a control, "" when there is none (HostControl.Build).
Friend Function KeyOf(ByVal ProgID As String) As String
    Dim k As Long
    If mAll Is Nothing Then Exit Function
    k = Find(ProgID)
    If k > 0 Then KeyOf = Item(k - 1).LicenseKey
End Function

' (as VB6: the first is number 0)
Private Function PlaceOf(ByVal Index As Variant) As Long
    If VarType(Index) = vbString Then PlaceOf = Find(Index) Else PlaceOf = CLng(Index) + 1
    If PlaceOf < 1 Or PlaceOf > All.Count Then RaiseNumber 9
End Function

Public Property Get Item(ByVal Index As Variant) As LicenseInfo
Attribute Item.VB_UserMemId = 0
    Set Item = All()(PlaceOf(Index))
End Property

Public Property Get Count() As Long
Attribute Count.VB_Ext_KEY = "Let", "450"
    Count = All.Count
End Property

Public Sub Remove(ByVal Index As Variant)
    All.Remove PlaceOf(Index)
End Sub

Public Sub Clear()
    Set mAll = Nothing
End Sub

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(All())
End Function
