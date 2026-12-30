VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0
  DataSourceBehavior  = 0
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Pla"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mName As String, mPoints As Long, mQuick As String, mSilent As String
Public Property Get Name() As String
Attribute Name.VB_MemberFlags = "34"
    Name = mName
End Property
Public Property Let Name(ByVal N As String)
    Say "      Let Name " & N
    mName = N
End Property
Public Property Get Points() As Long
Attribute Points.VB_MemberFlags = "4"
    Points = mPoints
End Property
Public Property Let Points(ByVal N As Long)
    Say "      Let Points " & N
    If N = 13 Then Err.Raise 5, "Pla", "not thirteen"
    mPoints = N
End Property
Public Property Get Quick() As String
Attribute Quick.VB_MemberFlags = "1004"
    Quick = mQuick
End Property
Public Property Let Quick(ByVal N As String)
    Say "      Let Quick " & N
    mQuick = N
End Property
Public Property Get Silent() As String
    Silent = mSilent
End Property
Public Property Let Silent(ByVal N As String)
    Say "      Let Silent " & N
    mSilent = N
End Property
Private Sub Class_Terminate()
    Say "      Pla is gone"
End Sub
