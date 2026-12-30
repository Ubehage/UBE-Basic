VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 1  'vbDataSource
END
Attribute VB_Name = "Men"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mRows As New Rows

Private Sub Class_Initialize()
    mRows.Add "Adam", 5, True
    mRows.Add "Bob", 6, False
    mRows.Current = 1
    DataMembers.Add "All"
End Sub

Private Sub Class_GetDataMember(DataMember As String, Data As Object)
    Set Data = mRows
End Sub

Public Sub GoTo1(ByVal Number As Long)
    mRows.Current = Number
    DataMemberChanged "All"
End Sub

Public Property Get Row() As Rows
    Set Row = mRows
End Property
