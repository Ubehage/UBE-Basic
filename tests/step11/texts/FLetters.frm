VERSION 5.00
Begin VB.Form FLetters 
   Caption         =   "Letters"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3000
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   1
      Text            =   "FLetters.frx":0024
      Top             =   960
      Width           =   2700
   End
   Begin VB.ListBox List1 
      Height          =   840
      Left            =   120
      List            =   "FLetters.frx":0000
      TabIndex        =   0
      Top             =   120
      Width           =   2700
   End
End
Attribute VB_Name = "FLetters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
