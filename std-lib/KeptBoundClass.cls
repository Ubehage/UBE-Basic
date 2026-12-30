VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "KeptBoundClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class module with Persistable 1 and DataBindingBehavior 1 or 2.
Option Explicit
Inherits BoundClass
Hides GetDataMember DataMembers DataMemberChanged

Friend Property Get GivesData() As Boolean
End Property
