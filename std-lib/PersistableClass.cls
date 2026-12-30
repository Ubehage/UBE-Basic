VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PersistableClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a class module with Persistable = 1 has besides its own (vb6-lang/23-components.md "Persistable classes"): the compiler makes such a class
' extend this one, or with DataSourceBehavior or DataBindingBehavior one that extends it (SourceModule.TakeBehaviors). Kept.bas stores its objects.
Option Explicit

Public Event InitProperties()
Public Event ReadProperties(PropBag As PropertyBag)
Public Event WriteProperties(PropBag As PropertyBag)

Private mChanged As Boolean

' Its objects can be stored. (One of those that extend this for their data alone says False.)
Friend Property Get Persists() As Boolean
    Persists = True
End Property

Friend Property Get IsChanged() As Boolean
    IsChanged = mChanged
End Property

Friend Property Let IsChanged(ByVal NewChanged As Boolean)
    mChanged = NewChanged
End Property

Friend Sub RaiseInit()
    mChanged = True
    RaiseEvent InitProperties
End Sub

Friend Sub RaiseRead(ByVal Bag As PropertyBag)
    RaiseEvent ReadProperties(Bag)
    mChanged = False
End Sub

Friend Sub RaiseWrite(ByVal Bag As PropertyBag)
    RaiseEvent WriteProperties(Bag)
End Sub

Public Sub PropertyChanged(Optional ByVal PropertyName As Variant)
    mChanged = True
End Sub
