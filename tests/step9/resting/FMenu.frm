VERSION 5.00
Begin VB.Form FMenu 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Menus"
   ClientHeight    =   3600
   ClientLeft      =   3000
   ClientTop       =   3000
   ClientWidth     =   6000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   240
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   400
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   3000
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   150
      Width           =   2000
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   250
      Left            =   120
      Top             =   2400
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuItem 
         Caption         =   "Item 0"
         Index           =   0
      End
   End
End
Attribute VB_Name = "FMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Keys As String               ' what Timer1 still presses, a letter each

Private Sub Form_Load()
    Dim i As Long
    For i = 0 To 7
        If i > 0 Then Load mnuItem(i): mnuItem(i).Caption = "Item " & i
        Combo1.AddItem "Line " & i
    Next
    Combo1.ListIndex = 0
End Sub

Private Sub mnuItem_Click(Index As Integer)
    Note1 "item." & Index
End Sub

Private Sub Combo1_Click()
    Note1 "line." & Combo1.ListIndex
End Sub

' (A timer goes on while a menu is open.)
Private Sub Timer1_Timer()
    If Keys = "" Then Timer1.Enabled = False: Exit Sub
    Press Left$(Keys, 1)
    Keys = Mid$(Keys, 2)
End Sub
