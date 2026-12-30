VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataSourceClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class module with DataSourceBehavior 1.
Option Explicit
Inherits BoundClass
Hides PropertyChanged CanPropertyChange InitProperties ReadProperties WriteProperties

Friend Property Get Persists() As Boolean
End Property

Friend Property Get TellsChanges() As Boolean
End Property
