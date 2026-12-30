VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 2
  DataSourceBehavior  = 0
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Con2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mAge As Long
Public Property Get Age() As Long
Attribute Age.VB_MemberFlags = "34"
    Age = mAge
End Property
Public Property Let Age(ByVal N As Long)
    Dim b As Boolean
    b = CanPropertyChange("Age")
    Say "    CanPropertyChange " & b
    mAge = N
    PropertyChanged "Age"
End Property
Public Sub Tell(ByVal Name As String)
    PropertyChanged Name
End Sub
Public Sub TellAll()
    PropertyChanged
End Sub
Public Function May(ByVal Name As String) As String
    On Error Resume Next
    May = CStr(CanPropertyChange(Name))
    If Err.Number <> 0 Then May = "error " & Err.Number
End Function
