VERSION 5.00
Begin VB.GtkForm GMany
   Caption         =   "Many controls of GTK"
   ClientHeight    =   7200
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   9000
   OLEDropMode     =   1
   Begin VB.GtkLabel Label1
      Height          =   300
      Left            =   120
      Caption         =   "Label"
      Top             =   120
      Width           =   1500
   End
   Begin VB.GtkTextBox Text1
      Height          =   420
      Left            =   120
      TabIndex        =   0
      Text            =   "Text"
      OLEDropMode     =   2
      Top             =   480
      Width           =   1500
   End
   Begin VB.GtkTextBox Text2
      Height          =   1200
      Left            =   120
      TabIndex        =   1
      MultiLine       =   -1
      ScrollBars      =   3
      Top             =   960
      Width           =   1500
   End
   Begin VB.GtkCommandButton Command1
      Height          =   420
      Left            =   120
      Caption         =   "&Command"
      TabIndex        =   2
      ToolTipText     =   "A tip"
      Top             =   2280
      Width           =   1500
   End
   Begin VB.GtkCommandButton Command2
      Height          =   900
      Left            =   120
      Caption         =   "Picture"
      Style           =   1
      TabIndex        =   3
      Top             =   2760
      Width           =   1500
   End
   Begin VB.GtkCheckBox Check1
      Height          =   360
      Left            =   120
      Caption         =   "Check"
      TabIndex        =   4
      Top             =   3720
      Width           =   1500
   End
   Begin VB.GtkOptionButton Option1
      Height          =   360
      Left            =   120
      Caption         =   "Option"
      TabIndex        =   5
      Top             =   4080
      Width           =   1500
   End
   Begin VB.GtkFrame Frame1
      Caption         =   "Frame"
      Height          =   1500
      Left            =   120
      TabIndex        =   6
      Top             =   4560
      Width           =   1700
      Begin VB.GtkOptionButton Option2
         Caption         =   "In it"
         Height          =   360
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   1200
      End
   End
   Begin VB.GtkListBox List1
      Height          =   1500
      Left            =   1980
      TabIndex        =   8
      Top             =   120
      Width           =   1800
   End
   Begin VB.GtkListBox List2
      Height          =   1500
      Left            =   1980
      Style           =   1
      TabIndex        =   9
      Top             =   1740
      Width           =   1800
   End
   Begin VB.GtkListBox List3
      Height          =   1200
      Left            =   1980
      Columns         =   2
      MultiSelect     =   2
      TabIndex        =   10
      Top             =   3360
      Width           =   1800
   End
   Begin VB.GtkComboBox Combo1
      Height          =   420
      Left            =   3960
      TabIndex        =   11
      Text            =   "One"
      Top             =   120
      Width           =   1800
   End
   Begin VB.GtkComboBox Combo2
      Height          =   1500
      Left            =   3960
      Style           =   1
      TabIndex        =   12
      Top             =   660
      Width           =   1800
   End
   Begin VB.GtkComboBox Combo3
      Height          =   420
      Left            =   3960
      Style           =   2
      TabIndex        =   13
      Top             =   2280
      Width           =   1800
   End
   Begin VB.GtkHScrollBar HScroll1
      Height          =   300
      Left            =   3960
      TabIndex        =   14
      Top             =   2820
      Width           =   1800
   End
   Begin VB.GtkVScrollBar VScroll1
      Height          =   1300
      Left            =   3960
      TabIndex        =   15
      Top             =   3240
      Width           =   300
   End
   Begin VB.GtkPictureBox Picture1
      Height          =   1300
      Left            =   4440
      AutoRedraw      =   -1
      TabIndex        =   16
      Top             =   3240
      Width           =   1300
   End
   Begin VB.GtkImage Image1
      Height          =   900
      Left            =   1980
      BorderStyle     =   1
      Top             =   4680
      Width           =   900
   End
   Begin VB.GtkShape Shape1
      Height          =   900
      Left            =   3000
      Shape           =   3
      FillStyle       =   0
      Top             =   4680
      Width           =   900
   End
   Begin VB.GtkLine Line1
      X1              =   4000
      X2              =   5700
      Y1              =   4700
      Y2              =   5600
   End
   Begin VB.GtkDriveListBox Drive1
      Height          =   420
      Left            =   5940
      TabIndex        =   17
      Top             =   120
      Width           =   2800
   End
   Begin VB.GtkDirListBox Dir1
      Height          =   1800
      Left            =   5940
      TabIndex        =   18
      Top             =   660
      Width           =   2800
   End
   Begin VB.GtkFileListBox File1
      Height          =   1980
      Left            =   5940
      TabIndex        =   19
      Top             =   2580
      Width           =   2800
   End
   Begin VB.GtkTimer Timer1
      Interval        =   20
      Left            =   6000
      Top             =   4700
   End
   Begin VB.GtkCommandButton Row
      Height          =   360
      Left            =   5940
      Caption         =   "Row"
      Index           =   0
      TabIndex        =   20
      Top             =   4700
      Width           =   1200
   End
   Begin VB.GtkMenu mnuFile
      Caption         =   "&File"
      Begin VB.GtkMenu mnuNew
         Caption         =   "&New"
         Shortcut        =   ^N
      End
      Begin VB.GtkMenu mnuRecent
         Caption         =   "File &1"
         Index           =   0
      End
      Begin VB.GtkMenu mnuMore
         Caption         =   "&More"
         Begin VB.GtkMenu mnuSmall
            Caption         =   "&Small"
         End
      End
   End
End
Attribute VB_Name = "GMany"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Ticks As Long

Private Sub Timer1_Timer()
    Ticks = Ticks + 1
End Sub

Private Sub GtkForm_Load()
    Dim i As Long
    Command2.Picture = LoadPicture("picture.ico")
    Set Image1.Picture = LoadPicture("picture.ico")
    Set Command1.MouseIcon = LoadPicture("picture.ico")
    Command1.MousePointer = 99
    For i = 1 To 20
        List1.AddItem "Item " & i: List2.AddItem "Item " & i: List3.AddItem "Item " & i
        Combo1.AddItem "Item " & i: Combo2.AddItem "Item " & i: Combo3.AddItem "Item " & i
    Next
    List1.FontBold = True
    Picture1.Line (0, 0)-(900, 900), vbRed, BF
    Picture1.Print "Words"
    For i = 1 To 5
        Load Row(i)
        Row(i).Top = 4700 + i * 370
        Row(i).Visible = True
        Load mnuRecent(i)
    Next
End Sub
