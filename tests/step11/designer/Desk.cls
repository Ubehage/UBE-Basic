VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Desk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Answers what the designer asks.
Option Explicit

Public WithEvents Design As Designer
Public WantArray As Boolean
Public Asked As Long
Public Changes As Long

Private Sub Class_Initialize()
    Set Design = New Designer
End Sub

Private Sub Design_Asking(ByVal Name As String, Yes As Boolean)
    Asked = Asked + 1
    Yes = WantArray
End Sub

Private Sub Design_Changed()
    Changes = Changes + 1
End Sub
