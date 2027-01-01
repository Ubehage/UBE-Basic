VERSION 5.00
Begin VB.Form FTry 
   Caption         =   "Click order"
   ClientHeight    =   4500
   ClientLeft      =   900
   ClientTop       =   900
   ClientWidth     =   6000
   ScaleHeight     =   4500
   ScaleWidth      =   6000
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   600
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   2400
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Graphical"
      Height          =   600
      Left            =   3000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   150
      Width           =   2400
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Check1"
      Height          =   600
      Left            =   150
      TabIndex        =   2
      Top             =   900
      Width           =   2400
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   600
      Left            =   3000
      TabIndex        =   3
      Top             =   900
      Width           =   2400
   End
   Begin VB.ListBox List1 
      Height          =   1035
      Left            =   150
      TabIndex        =   4
      Top             =   1650
      Width           =   2400
   End
   Begin VB.ListBox List2 
      Height          =   735
      Left            =   150
      Style           =   1  'Checkbox
      TabIndex        =   8
      Top             =   3675
      Width           =   2400
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   3000
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1650
      Width           =   2400
   End
   Begin VB.PictureBox Picture1 
      Height          =   600
      Left            =   150
      ScaleHeight     =   540
      ScaleWidth      =   2340
      TabIndex        =   6
      Top             =   3000
      Width           =   2400
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   600
      Left            =   3000
      TabIndex        =   7
      Top             =   3000
      Width           =   2400
   End
End
Attribute VB_Name = "FTry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' A click on each control; what its Click does: COrder.InClick.

Private Sub Form_Load()
    Dim i As Long
    For i = 1 To 4: List1.AddItem "line " & i: List2.AddItem "line " & i: Combo1.AddItem "line " & i: Next i
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Note "Unload"
End Sub

Private Sub Command1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Down"
End Sub
Private Sub Command1_Click()
    InClick Me, Command1
End Sub
Private Sub Command1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Up"
End Sub

Private Sub Command2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Down"
End Sub
Private Sub Command2_Click()
    InClick Me, Command2
End Sub
Private Sub Command2_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Up"
End Sub

Private Sub Check1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Down"
End Sub
Private Sub Check1_Click()
    InClick Me, Check1
End Sub
Private Sub Check1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Up"
End Sub

Private Sub Option1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Down"
End Sub
Private Sub Option1_Click()
    InClick Me, Option1
End Sub
Private Sub Option1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Up"
End Sub

Private Sub List1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Down"
End Sub
Private Sub List1_Click()
    InClick Me, List1
End Sub
Private Sub List1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Up"
End Sub

Private Sub List2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Down"
End Sub
Private Sub List2_Click()
    InClick Me, List2
End Sub
Private Sub List2_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Up"
End Sub

Private Sub Combo1_DropDown()
    Note "DropDown"
End Sub
Private Sub Combo1_Click()
    InClick Me, Combo1
End Sub

Private Sub Picture1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Down"
End Sub
Private Sub Picture1_Click()
    InClick Me, Picture1
End Sub
Private Sub Picture1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Up"
End Sub

Private Sub Label1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Down"
End Sub
Private Sub Label1_Click()
    InClick Me, Label1
End Sub
Private Sub Label1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Up"
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "FormDown"
End Sub
Private Sub Form_Click()
    Note "FormClick"
End Sub
Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "FormUp"
End Sub
