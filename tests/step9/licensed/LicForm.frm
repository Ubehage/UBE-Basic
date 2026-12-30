VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeLic.ocx"
Begin VB.Form LicForm
   Caption         =   "With a control that needs a license"
   ClientHeight    =   2400
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   5400
   ScaleHeight     =   2400
   ScaleWidth      =   5400
   StartUpPosition =   0  'Manual
   Begin UbeLic.Stamp Stamp1
      Height          =   900
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   2400
   End
End
Attribute VB_Name = "LicForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
