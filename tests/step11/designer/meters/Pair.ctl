VERSION 5.00
Begin VB.UserControl Pair 
   ClientHeight    =   1215
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   ScaleHeight     =   1215
   ScaleWidth      =   3000
   Begin Meters.Meter Meter2 
      Height          =   495
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   873
      BarColor        =   8438015
      Caption         =   "low"
      Value           =   20
   End
   Begin Meters.Meter Meter1 
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   873
      Caption         =   "high"
      Value           =   80
   End
End
Attribute VB_Name = "Pair"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
