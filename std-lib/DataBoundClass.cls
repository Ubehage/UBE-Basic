VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataBoundClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class module with DataBindingBehavior 1 or 2.
Option Explicit
Inherits BoundClass
Hides GetDataMember DataMembers DataMemberChanged InitProperties ReadProperties WriteProperties

Friend Property Get Persists() As Boolean
End Property

Friend Property Get GivesData() As Boolean
End Property
