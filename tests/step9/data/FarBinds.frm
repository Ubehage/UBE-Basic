VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeMeters.ocx"
Begin VB.Form FarForm 
   Caption         =   "An ActiveX control that shows a field"
   ClientHeight    =   1500
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   6000
   ScaleHeight     =   1500
   ScaleWidth      =   6000
   Begin FarBinds.Giver Giver1 
      Height          =   480
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1200
   End
   Begin UbeMeters.Meter Meter1 
      DataField       =   "Points"
      DataSource      =   "Giver1"
      Height          =   360
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   3000
   End
End
Attribute VB_Name = "FarForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
