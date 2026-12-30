VERSION 5.00
Object = "*\Adial\Dials.ube"
Begin VB.Form FShop 
   Caption         =   "Shop"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3600
   LinkTopic       =   "FShop"
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   StartUpPosition =   3  'Windows Default
   Begin Dials.Dial Dial1 
      Height          =   855
      Left            =   240
      TabIndex        =   1
      Top             =   1200
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   1508
   End
   Begin VB.CommandButton Add 
      Caption         =   "Add"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "FShop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTill As Till

Private Sub Add_Click()
    If mTill Is Nothing Then Set mTill = New Till
    mTill.Take Price(3)
    Dial1.Value = mTill.Total
    Debug.Print "total"; mTill.Total; App.Path
End Sub
