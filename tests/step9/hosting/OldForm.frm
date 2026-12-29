VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{12345678-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "NOWHERE.OCX"
Begin VB.Form OldForm 
   Caption         =   "Old"
   ClientHeight    =   4000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7200
   Begin MSComctlLib.ProgressBar Bar1 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList Pics 
      Left            =   600
      Top             =   960
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Key             =   "one"
         EndProperty
      EndProperty
   End
   Begin Nowhere.Thing Thing1 
      Height          =   375
      Left            =   120
      Top             =   700
      Width           =   3000
      Some            =   3
   End
End
Attribute VB_Name = "OldForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Bar1.Value = 50
    Thing1.Whatever = 3
    Thing1.Left = 5
End Sub
Private Sub Thing1_Anything()
End Sub
