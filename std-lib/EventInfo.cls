VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EventInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An event of a UserControl as VBControlExtender's ObjectEvent tells it (vb6-lang/23-components.md "VBControlExtender").
Option Explicit

Private mName As String
Private mParameters As EventParameters

' Names: those of the parameters, with "|" between; List: the addresses of the references to their values.
Friend Sub Start(ByVal EventName As String, ByVal Names As String, ByVal List As LongLong)
    mName = EventName
    Set mParameters = New EventParameters
    mParameters.Start Names, List
End Sub

' The event is over: the parameters keep their values.
Friend Sub Finish()
    mParameters.Finish
End Sub

Public Property Get Name() As String
Attribute Name.VB_UserMemId = 0
    Name = mName
End Property

Public Property Get EventParameters() As EventParameters
    Set EventParameters = mParameters
End Property
