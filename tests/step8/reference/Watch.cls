VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Watch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents rs As ADODB.Recordset
Private WithEvents cn As ADODB.Connection
Private WithEvents other As ADODB.Recordset
Public Name As String
Public StopMoves As Boolean

Private Sub Class_Terminate()
    If Name <> "" Then Say Name & " ends"
End Sub

Public Sub Connect(ByVal Text As String)
    Set cn = New ADODB.Connection
    On Error Resume Next
    cn.Open Text
    Say "Open gives an error: " & (Err.Number <> 0) & ", state " & cn.State
End Sub

Public Sub Both(ByVal A As ADODB.Recordset)
    Set rs = A
    Set other = A
End Sub

Private Sub cn_WillConnect(ConnectionString As String, UserID As String, Password As String, Options As Long, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
    Say "WillConnect [" & ConnectionString & "] [" & UserID & "] [" & Password & "] " & Options & " " & adStatus & " " & (pConnection Is cn)
    ConnectionString = "Provider=NoSuchThing2"
    UserID = "someone"
End Sub

Private Sub cn_ConnectComplete(ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
    Say "ConnectComplete " & (pError Is Nothing) & " " & adStatus
    If Not pError Is Nothing Then Say "  " & Hex$(pError.Number)
End Sub

Private Sub rs_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Say Name & " WillMove " & adReason & " " & adStatus & " " & (pRecordset Is rs)
    If StopMoves Then adStatus = adStatusCancel
End Sub

Private Sub rs_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Say Name & " MoveComplete " & adReason & " " & (pError Is Nothing) & " " & adStatus & " eof " & pRecordset.EOF
End Sub

Private Sub rs_EndOfRecordset(fMoreData As Boolean, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Say Name & " EndOfRecordset " & fMoreData & " " & adStatus
End Sub

Private Sub rs_WillChangeField(ByVal cFields As Long, ByVal Fields As Variant, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim i As Long, s As String
    For i = LBound(Fields) To UBound(Fields)
        s = s & " " & Fields(i).Name & "=" & Fields(i).Value
    Next
    Say Name & " WillChangeField " & cFields & s & " " & VarType(Fields) & " " & adStatus
End Sub

Private Sub rs_FieldChangeComplete(ByVal cFields As Long, ByVal Fields As Variant, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Say Name & " FieldChangeComplete " & cFields & " " & Fields(0).Value
End Sub

Private Sub rs_RecordChangeComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal cRecords As Long, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Say Name & " RecordChangeComplete " & adReason & " " & cRecords
End Sub

Private Sub other_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Say Name & " other MoveComplete " & adReason
End Sub
