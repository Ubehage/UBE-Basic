VERSION 5.00
Begin VB.Form Ground 
   AutoRedraw      =   -1  'True
   Caption         =   "Pasted pictures"
   ClientHeight    =   300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   500
   ScaleMode       =   3  'Pixel
   Begin VB.PictureBox Box 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Index           =   0
      Left            =   0
      ScaleMode       =   3  'Pixel
      Top             =   0
      Visible         =   0   'False
      Width           =   1500
   End
End
Attribute VB_Name = "Ground"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
