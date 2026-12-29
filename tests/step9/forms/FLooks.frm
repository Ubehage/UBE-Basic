VERSION 5.00
Begin VB.Form FLooks 
   Caption         =   "Looks"
   BackColor       =   &H00FFE0C0&
   ClientHeight    =   6600
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   9000
   LinkTopic       =   "FLooks"
   ScaleHeight     =   6600
   ScaleWidth      =   9000
   StartUpPosition =   0  'Manual
   Begin VB.CommandButton CommandButton1 
      Caption         =   "Focus"
      Height          =   400
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1300
   End
   Begin VB.CommandButton CommandButton2 
      Caption         =   "&Default"
      Default         =   -1
      Height          =   400
      Left            =   1560
      TabIndex        =   1
      Top             =   120
      Width           =   1300
   End
   Begin VB.CommandButton CommandButton3 
      Caption         =   "Disabled"
      Enabled         =   0
      Height          =   400
      Left            =   3000
      TabIndex        =   2
      Top             =   120
      Width           =   1300
   End
   Begin VB.CommandButton CommandButton4 
      Caption         =   "Two lines in this button"
      Height          =   600
      Left            =   4440
      TabIndex        =   3
      Top             =   120
      Width           =   1300
   End
   Begin VB.CommandButton CommandButton5 
      Caption         =   "Font"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0
         Italic          =   -1
         Strikethrough   =   0
      EndProperty
      Height          =   600
      Left            =   5880
      TabIndex        =   4
      Top             =   120
      Width           =   1300
   End
   Begin VB.CommandButton CommandButton6 
      Caption         =   "Color && so"
      BackColor       =   &H0000FF00&
      Height          =   400
      Left            =   7320
      TabIndex        =   5
      Top             =   120
      Width           =   1300
   End
   Begin VB.Label Label1 
      Caption         =   "&Left"
      Height          =   300
      Left            =   120
      TabIndex        =   6
      Top             =   960
      Width           =   1300
   End
   Begin VB.Label Label2 
      Caption         =   "Right"
      Alignment       =   1
      Height          =   300
      Left            =   1560
      TabIndex        =   7
      Top             =   960
      Width           =   1300
   End
   Begin VB.Label Label3 
      Caption         =   "Center"
      Alignment       =   2
      BorderStyle     =   1
      Height          =   300
      Left            =   3000
      TabIndex        =   8
      Top             =   960
      Width           =   1300
   End
   Begin VB.Label Label4 
      Caption         =   "Flat border"
      Appearance      =   0
      BorderStyle     =   1
      ForeColor       =   &H80000008&
      BackColor       =   &H80000005&
      Height          =   300
      Left            =   4440
      TabIndex        =   9
      Top             =   960
      Width           =   1300
   End
   Begin VB.Label Label5 
      Caption         =   "Transparent"
      BackStyle       =   0
      Height          =   300
      Left            =   5880
      TabIndex        =   10
      Top             =   960
      Width           =   1300
   End
   Begin VB.Label Label6 
      Caption         =   "Disabled"
      Enabled         =   0
      Height          =   300
      Left            =   7320
      TabIndex        =   11
      Top             =   960
      Width           =   1300
   End
   Begin VB.Label Label7 
      Caption         =   "A text that is wrapped because it is too long for one line"
      BorderStyle     =   1
      Height          =   900
      Left            =   120
      TabIndex        =   12
      Top             =   1440
      Width           =   1300
   End
   Begin VB.Label Label8 
      Caption         =   "Auto size of a long text"
      AutoSize        =   -1
      BackColor       =   &H0000FFFF&
      Height          =   300
      Left            =   1560
      TabIndex        =   13
      Top             =   1440
      Width           =   1300
   End
   Begin VB.Label Label9 
      Caption         =   "Big"
      AutoSize        =   -1
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   -1
         Italic          =   0
         Strikethrough   =   0
      EndProperty
      Height          =   300
      Left            =   5880
      TabIndex        =   14
      Top             =   1440
      Width           =   1300
   End
   Begin VB.Label Label10 
      Caption         =   "Wrapped and sized by itself"
      AutoSize        =   -1
      WordWrap        =   -1
      BorderStyle     =   1
      Height          =   300
      Left            =   7320
      TabIndex        =   15
      Top             =   1440
      Width           =   1000
   End
   Begin VB.Label Label11 
      Caption         =   "no & mnemonic &x"
      UseMnemonic     =   0
      Height          =   300
      Left            =   1560
      TabIndex        =   16
      Top             =   1920
      Width           =   1800
   End
   Begin VB.Label Label12 
      Caption         =   "struck"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0
         Italic          =   0
         Strikethrough   =   -1
      EndProperty
      Height          =   300
      Left            =   3500
      TabIndex        =   17
      Top             =   1920
      Width           =   1800
   End
   Begin VB.TextBox TextBox1 
      Text            =   "Left"
      Height          =   375
      Left            =   120
      TabIndex        =   18
      Top             =   2640
      Width           =   1600
   End
   Begin VB.TextBox TextBox2 
      Text            =   "Right"
      Alignment       =   1
      Height          =   375
      Left            =   1860
      TabIndex        =   19
      Top             =   2640
      Width           =   1600
   End
   Begin VB.TextBox TextBox3 
      Text            =   "Center"
      Alignment       =   2
      Height          =   375
      Left            =   3600
      TabIndex        =   20
      Top             =   2640
      Width           =   1600
   End
   Begin VB.TextBox TextBox4 
      Text            =   "Disabled"
      Enabled         =   0
      Height          =   375
      Left            =   5340
      TabIndex        =   21
      Top             =   2640
      Width           =   1600
   End
   Begin VB.TextBox TextBox5 
      Text            =   "Locked"
      Locked          =   -1
      BackColor       =   &H00C0FFC0&
      Height          =   375
      Left            =   7080
      TabIndex        =   22
      Top             =   2640
      Width           =   1600
   End
   Begin VB.TextBox TextBox6 
      Text            =   "Flat"
      Appearance      =   0
      Height          =   375
      Left            =   120
      TabIndex        =   23
      Top             =   3240
      Width           =   1600
   End
   Begin VB.TextBox TextBox7 
      Text            =   "No border"
      BorderStyle     =   0
      Height          =   375
      Left            =   1860
      TabIndex        =   24
      Top             =   3240
      Width           =   1600
   End
   Begin VB.TextBox TextBox8 
      Text            =   "secret"
      PasswordChar    =   "*"
      Height          =   375
      Left            =   3600
      TabIndex        =   25
      Top             =   3240
      Width           =   1600
   End
   Begin VB.TextBox TextBox9 
      Text            =   "Color"
      ForeColor       =   &H000000FF&
      BackColor       =   &H00FFFF80&
      Height          =   375
      Left            =   5340
      TabIndex        =   26
      Top             =   3240
      Width           =   1600
   End
   Begin VB.TextBox TextBox10 
      Text            =   "Font"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0
         Italic          =   0
         Strikethrough   =   0
      EndProperty
      Height          =   500
      Left            =   7080
      TabIndex        =   27
      Top             =   3240
      Width           =   1600
   End
   Begin VB.TextBox TextBox11 
      Text            =   "Several lines and a word wrap because there is no horizontal bar"
      MultiLine       =   -1
      ScrollBars      =   2
      Height          =   1200
      Left            =   120
      TabIndex        =   28
      Top             =   3960
      Width           =   2600
   End
   Begin VB.TextBox TextBox12 
      Text            =   "With a horizontal bar the text is not wrapped at all"
      MultiLine       =   -1
      ScrollBars      =   1
      Height          =   1200
      Left            =   3000
      TabIndex        =   29
      Top             =   3960
      Width           =   2600
   End
   Begin VB.TextBox TextBox13 
      Text            =   "Both"
      MultiLine       =   -1
      ScrollBars      =   3
      Height          =   1200
      Left            =   5880
      TabIndex        =   30
      Top             =   3960
      Width           =   2600
   End
   Begin VB.Label Label13 
      Caption         =   "Over: the first label of the file is on top"
      BackColor       =   &H00C0C0FF&
      Height          =   300
      Left            =   120
      TabIndex        =   31
      Top             =   5400
      Width           =   8000
   End
   Begin VB.Label Label14 
      Caption         =   "Under: this one comes later in the file, so it lies below"
      BackColor       =   &H0080FF80&
      Height          =   300
      Left            =   300
      TabIndex        =   32
      Top             =   5500
      Width           =   8000
   End
End
Attribute VB_Name = "FLooks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
