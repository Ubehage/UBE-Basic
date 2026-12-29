VERSION 5.00
Begin VB.Form DataForm 
   Caption         =   "The Data control"
   ClientHeight    =   4800
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   7800
   ScaleHeight     =   4800
   ScaleWidth      =   7800
   Begin VB.Data Data1 
      Caption         =   "People"
      Height          =   345
      Left            =   120
      Top             =   120
      Width           =   3000
   End
   Begin VB.TextBox Text1 
      DataField       =   "Name"
      DataSource      =   "Data1"
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   3000
   End
   Begin VB.TextBox Text2 
      DataField       =   "Num"
      DataSource      =   "Data1"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   960
      Width           =   3000
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Flag"
      DataField       =   "Flag"
      DataSource      =   "Data1"
      Height          =   300
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   3000
   End
   Begin VB.Label Label1 
      DataField       =   "Name"
      DataSource      =   "Data1"
      Height          =   300
      Left            =   120
      TabIndex        =   3
      Top             =   1680
      Width           =   3000
   End
   Begin VB.ComboBox Combo1 
      DataField       =   "Name"
      DataSource      =   "Data1"
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Top             =   2040
      Width           =   3000
   End
   Begin VB.ListBox List1 
      DataField       =   "Name"
      DataSource      =   "Data1"
      Height          =   840
      Left            =   120
      TabIndex        =   5
      Top             =   2460
      Width           =   3000
   End
   Begin VB.PictureBox Picture1 
      DataField       =   "Pic"
      DataSource      =   "Data1"
      Height          =   900
      Left            =   120
      TabIndex        =   6
      Top             =   3420
      Width           =   900
   End
   Begin VB.Data Data2 
      Appearance      =   0  'Flat
      Caption         =   "flat"
      Height          =   345
      Left            =   3600
      Top             =   120
      Width           =   3000
   End
   Begin VB.TextBox Text3 
      DataField       =   "Name"
      DataSource      =   "Data2"
      Height          =   300
      Left            =   3600
      TabIndex        =   7
      Top             =   2040
      Width           =   3000
   End
   Begin VB.Data Tall 
      Caption         =   "tall"
      Height          =   900
      Left            =   3600
      Top             =   600
      Width           =   3000
   End
   Begin VB.Data Narrow 
      Caption         =   "narrow"
      Height          =   345
      Left            =   3600
      Top             =   1620
      Width           =   900
   End
   Begin VB.Data Off 
      BackColor       =   &H0000FFFF&
      Caption         =   "off"
      Enabled         =   0   'False
      Height          =   345
      Left            =   3600
      Top             =   2520
      Width           =   3000
   End
   Begin VB.Data Low 
      Align           =   2  'Align Bottom
      Caption         =   "aligned"
      Height          =   345
      Left            =   0
      Top             =   4455
      Width           =   7800
   End
End
Attribute VB_Name = "DataForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public WantAction As Long          ' 99: as it comes
Public WantSave As Long
Public Shows As Long               ' Response
Public File As String

Private Sub Form_Load()
    Data1.DatabaseName = File: Data1.RecordSource = "T"
End Sub

Private Sub Data1_Validate(Action As Integer, Save As Integer)
    Tell "Validate " & Action & " " & Save
    If WantAction <> 99 Then Action = WantAction
    If WantSave <> 99 Then Save = WantSave
End Sub

Private Sub Data1_Reposition()
    Tell "Reposition"
End Sub

Private Sub Data1_Error(DataErr As Integer, Response As Integer)
    Tell "Error " & DataErr & " " & Err.Number
    Response = Shows
End Sub

Private Sub Data1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "down"
End Sub

Private Sub Data1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "up"
End Sub

Private Sub Data1_Resize()
    Tell "Resize"
End Sub

Private Sub Low_Resize()
    Tell "Low_Resize"
End Sub

Private Sub Text1_Change()
    Tell "Text1 " & Text1.Text
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Tell "QueryUnload"
End Sub
