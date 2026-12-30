VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 1
  DataSourceBehavior  = 0
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Pers"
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
    mName = N: PropertyChanged "Name"
End Property
Public Property Get Points() As Long
Attribute Points.VB_MemberFlags = "4"
    Points = mPoints
End Property
Public Property Let Points(ByVal N As Long)
    Say "      Let Points " & N
    If N = 13 Then Err.Raise 5, "Pers", "not thirteen"
    mPoints = N: PropertyChanged "Points"
End Property
Public Property Get Quick() As String
Attribute Quick.VB_MemberFlags = "1004"
    Quick = mQuick
End Property
Public Property Let Quick(ByVal N As String)
    Say "      Let Quick " & N
    mQuick = N: PropertyChanged "Quick"
End Property
Public Property Get Silent() As String
    Silent = mSilent
End Property
Public Property Let Silent(ByVal N As String)
    Say "      Let Silent " & N
    mSilent = N
End Property
Public Function May() As Boolean
    May = CanPropertyChange("Name")
End Function
Public Sub TellAll()
    PropertyChanged
End Sub
Private Sub Class_Terminate()
    Say "      Pers is gone"
End Sub
