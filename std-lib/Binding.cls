VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Binding"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A property of any object that shows a field of a record: one of a BindingCollection (vb6-lang/23-components.md "BindingCollection"). The object may be
' of a class with DataBindingBehavior 1 or 2, which tells of its changes; what another one changes is written only after DataChanged = True.
Option Explicit
Inherits DataBinding
Hides DataMember DataSource DataSourceName IsBindable IsDataSource

Private mHome As LongLong         ' the BindingCollection, 0: it is in none any more
Private mKey As String
Private mNote As LongLong         ' what the object tells (HostBinds.NoteNew)

Friend Sub Begin(ByVal Home As LongLong, ByVal Object1 As Object, ByVal Name As String, ByVal Key1 As String)
    mHome = Home
    mKey = Key1
    Rename Name
    Listen Object1
End Sub

Private Sub Class_Terminate()
    Listen Nothing
End Sub

' It is taken out of its collection. (The program may have it still.)
Friend Sub Leave()
    mHome = 0
    TakeFrom Nothing, ""
End Sub

Friend Sub Trouble(ByVal Number As Long, ByVal What As String)
    Dim c As BindingCollection
    If mHome = 0 Then Exit Sub
    ObjAddRef mHome
    MemLongLong(VarPtr(c)) = mHome
    c.Refused Number, What, Me
End Sub

Private Sub Listen(ByVal To1 As Object)
    If mNote <> 0 Then NoteEnd mNote: mNote = 0
    Set Thing = To1
    If Not To1 Is Nothing Then mNote = NoteNew(ObjPtr(Me), ObjPtr(To1), AddressOf HostBinds.BindingHears)
End Sub

' The object says that its member Id has another value (-1: any).
Friend Sub Heard(ByVal Id As Long)
    If Id <> -1 Then If Id <> MemberNumber(ObjPtr(Thing), PropertyName) Then Exit Sub
    Altered
End Sub

Public Property Get Object() As Object
    Set Object = Thing
End Property

Public Property Set Object(ByVal NewObject As Object)
    Listen NewObject
    ShowAgain
End Property

Public Property Get PropertyName() As String
Attribute PropertyName.VB_UserMemId = 0
    PropertyName = OwnName
End Property

Public Property Let PropertyName(ByVal NewName As String)
    Rename NewName
    ShowAgain
End Property

Public Property Get Key() As String
    Key = mKey
End Property
