VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BoundClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a class module with Persistable 1, DataSourceBehavior 1 and DataBindingBehavior 1 or 2 has besides its own (vb6-lang/23-components.md "The hidden
' class-module interfaces"): the compiler makes such a class extend this one, or one of those that have only a part of it (DataClass, DataSourceClass,
' DataBoundClass, KeptSourceClass, KeptBoundClass).
Option Explicit
Inherits PersistableClass

Public Event GetDataMember(DataMember As String, Data As Object)

Private mPart As SourcePart
Private mWatchers As Listeners    ' the IPropertyNotifySinks of others

Private Sub Class_Initialize()
    GiversReady
End Sub

' What it is for others. (The classes that extend this with only a part of it say False.)
Friend Property Get GivesData() As Boolean
    GivesData = True
End Property

Friend Property Get TellsChanges() As Boolean
    TellsChanges = True
End Property

Friend Property Get Watchers() As Listeners
    If mWatchers Is Nothing Then Set mWatchers = New Listeners
    Set Watchers = mWatchers
End Property

Friend Property Get Part() As SourcePart
    If mPart Is Nothing Then Set mPart = New SourcePart
    Set Part = mPart
End Property

Friend Function AskMember(ByVal Member As String) As Object
    RaiseEvent GetDataMember(Member, AskMember)
End Function

Public Property Get DataMembers() As DataMembers
    Set DataMembers = Part.Members
End Property

' What GetDataMember gives for that name is another thing now.
Public Sub DataMemberChanged(ByVal DataMember As String)
    Part.Again Me, DataMember
End Sub

' Whoever shows a record in the object hears of it.
Public Sub PropertyChanged(Optional ByVal PropertyName As Variant)
    Dim all() As LongLong, n As Long, i As Long, k As Long, id As Long, name As String
    IsChanged = True
    If mWatchers Is Nothing Then Exit Sub
    n = mWatchers.All(all)
    If n = 0 Then Exit Sub
    If Not IsMissing(PropertyName) Then name = PropertyName
    id = MemberNumber(ObjPtr(Me), name)
    For i = 0 To n - 1
        k = ComCall(all(i), 3, id)                ' OnChanged
        ObjRelease all(i)
    Next
End Sub

' False when one of those says no. (VB6 says False also when there is none, but True for a UserControl.)
Public Function CanPropertyChange(ByVal PropertyName As String) As Boolean
    Dim all() As LongLong, n As Long, i As Long, id As Long
    CanPropertyChange = True
    If mWatchers Is Nothing Then Exit Function
    n = mWatchers.All(all)
    If n = 0 Then Exit Function
    id = MemberNumber(ObjPtr(Me), PropertyName)
    For i = 0 To n - 1
        If CanPropertyChange Then If ComCall(all(i), 4, id) = 1 Then CanPropertyChange = False        ' OnRequestEdit
        ObjRelease all(i)
    Next
End Function
