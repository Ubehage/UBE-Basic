VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0
  DataSourceBehavior  = 1
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Src"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Give As Object

Private Sub Class_Initialize()
    DataMembers.Add "One"
    DataMembers.Add "Two"
End Sub
Private Sub Class_GetDataMember(DataMember As String, Data As Object)
    Say "    event GetDataMember [" & DataMember & "] null " & (StrPtr(DataMember) = 0) & ", Data is Nothing " & (Data Is Nothing)
    If DataMember = "error" Then Err.Raise 1234 + vbObjectError, "Src", "refused"
    Set Data = Give
End Sub
Public Sub Tell(ByVal Name As String)
    DataMemberChanged Name
End Sub
Public Sub More(ByVal Name As String)
    DataMembers.Add Name
End Sub
Public Sub Less(ByVal Name As String)
    DataMembers.Remove Name
End Sub
Public Sub None()
    DataMembers.Clear
End Sub
Public Function Names() As String
    Dim v As Variant
    For Each v In DataMembers
        Names = Names & v & ","
    Next
End Function
