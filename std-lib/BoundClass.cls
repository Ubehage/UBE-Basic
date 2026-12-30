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

' (Only a component that binds classes themselves, Microsoft's BindingCollection, listens to PropertyChanged and asks this; it has no 64-bit version.)
Public Function CanPropertyChange(ByVal PropertyName As String) As Boolean
    CanPropertyChange = True
End Function
