VERSION 5.00
Begin VB.UserControl Giver 
   ClientHeight    =   480
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   DataSourceBehavior=   1  'vbDataSource
   ScaleHeight     =   480
   ScaleWidth      =   1200
   Begin VB.CommandButton Command1 
      Caption         =   "Next"
      Height          =   480
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   1200
   End
End
Attribute VB_Name = "Giver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A UserControl that is a data source.
Option Explicit
Private mRows As New Rows

Private Sub UserControl_Initialize()
    mRows.Add "one", 1&, True: mRows.Add "two", 2&, False: mRows.Add Null, Null, True
    mRows.Current = 1
End Sub

Private Sub UserControl_GetDataMember(DataMember As String, Data As Object)
    Set Data = mRows
End Sub

Public Property Get Rows() As Object
    Set Rows = mRows
End Property

Public Sub MoveTo(ByVal Number As Long)
    mRows.Current = Number
    DataMemberChanged ""
End Sub

Private Sub Command1_Click()
    MoveTo mRows.Current Mod mRows.Count + 1
End Sub
