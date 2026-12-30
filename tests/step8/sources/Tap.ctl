VERSION 5.00
Begin VB.UserControl Tap 
   ClientHeight    =   480
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   DataSourceBehavior=   1  'vbDataSource
   ScaleHeight     =   480
   ScaleWidth      =   1200
   Begin VB.Label Label1 
      Caption         =   "Tap 1"
      Height          =   300
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   1100
   End
End
Attribute VB_Name = "Tap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' An ActiveX control that is a data source.
Option Explicit
Private mRows As New Rows

Private Sub UserControl_Initialize()
    mRows.Add "one", 1&, True: mRows.Add "two", 2&, False
    mRows.Current = 1
End Sub

Private Sub UserControl_GetDataMember(DataMember As String, Data As Object)
    Set Data = mRows
End Sub

Public Property Get Rows() As Rows
    Set Rows = mRows
End Property

' What the control sees around it.
Public Property Get Around() As String
    Around = Extender.Name & " " & Extender.Left & " " & Extender.Tag & " " & Extender.Container.Caption & " " & Parent.ScaleWidth & " " & Parent.Controls.Count
End Property

Public Sub MoveTo(ByVal Number As Long)
    mRows.Current = Number
    Label1.Caption = "Tap " & Number
    DataMemberChanged ""
End Sub
