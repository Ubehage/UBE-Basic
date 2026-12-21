VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Kid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String

'Fails while Module1.Fail is set.
Private Sub Class_Initialize()
  If Fail Then Err.Raise 5
  Name = "kid"
End Sub
