VERSION 5.00
Begin VB.Form FGaps 
   Caption         =   "Gaps"
   ClientHeight    =   1800
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   3600
   Palette         =   "FGaps.frx":0000
   PaletteMode     =   2  'Custom
   ScaleHeight     =   1800
   ScaleWidth      =   3600
   Begin Gaps.Spot Spot1 
      Height          =   600
      Left            =   1800
      Top             =   120
      Width           =   900
   End
   Begin VB.CheckBox Check1 
      Caption         =   "check"
      Height          =   300
      Left            =   120
      Top             =   120
      Width           =   1200
   End
   Begin VB.Timer Timer1 
      Left            =   3000
      Top             =   120
   End
   Begin VB.Label Label1 
      Caption         =   "here"
      Height          =   300
      Left            =   120
      Top             =   600
      Width           =   1200
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   1200
      Y1              =   1200
      Y2              =   1200
   End
   Begin VB.Shape Shape1 
      Height          =   300
      Left            =   1800
      Top             =   1080
      Width           =   600
   End
End
Attribute VB_Name = "FGaps"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Property Get Part(ByVal I As Long) As Long
    Part = I
End Property

Public Property Get Three() As Long
    Three = 3
End Property
