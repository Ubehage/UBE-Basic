VERSION 5.00
Begin VB.GtkForm GFiles
   Caption         =   "Files, shapes and lines"
   ClientHeight    =   6000
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   9000
   Begin VB.GtkDriveListBox Drive1
      Height          =   420
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2700
   End
   Begin VB.GtkDirListBox Dir1
      Height          =   2400
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Width           =   2700
   End
   Begin VB.GtkFileListBox File1
      Height          =   3000
      Left            =   3120
      MultiSelect     =   2  'Extended
      TabIndex        =   2
      Top             =   240
      Width           =   2700
   End
   Begin VB.GtkCommandButton Command1
      Caption         =   "Above"
      Height          =   420
      Left            =   7000
      TabIndex        =   3
      Top             =   700
      Width           =   1200
   End
   Begin VB.GtkLabel Label1
      BackStyle       =   0  'Transparent
      Caption         =   "Under the oval"
      Height          =   300
      Left            =   6500
      Top             =   2300
      Width           =   1800
   End
   Begin VB.GtkShape ShapeBack
      BackColor       =   &H00FFE0C0&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00800000&
      BorderWidth     =   5
      Height          =   1500
      Left            =   6240
      Shape           =   4  'Rounded Rectangle
      Top             =   240
      Width           =   2500
   End
   Begin VB.GtkShape ShapeOval
      BorderColor     =   &H000000FF&
      BorderWidth     =   3
      Height          =   900
      Left            =   6240
      Shape           =   2  'Oval
      Top             =   2000
      Width           =   2500
   End
   Begin VB.GtkShape Shape1
      BorderStyle     =   1
      FillColor       =   &H0000C000&
      FillStyle       =   2
      Height          =   900
      Index           =   0
      Left            =   240
      Shape           =   0
      Top             =   3600
      Width           =   1260
   End
   Begin VB.GtkShape Shape1
      BorderStyle     =   2
      FillColor       =   &H0000C000&
      FillStyle       =   3
      Height          =   900
      Index           =   1
      Left            =   1680
      Shape           =   1
      Top             =   3600
      Width           =   1260
   End
   Begin VB.GtkShape Shape1
      BorderStyle     =   3
      FillColor       =   &H0000C000&
      FillStyle       =   4
      Height          =   900
      Index           =   2
      Left            =   3120
      Shape           =   2
      Top             =   3600
      Width           =   1260
   End
   Begin VB.GtkShape Shape1
      BorderStyle     =   4
      FillColor       =   &H0000C000&
      FillStyle       =   5
      Height          =   900
      Index           =   3
      Left            =   4560
      Shape           =   3
      Top             =   3600
      Width           =   1260
   End
   Begin VB.GtkShape Shape1
      BorderStyle     =   5
      FillColor       =   &H0000C000&
      FillStyle       =   6
      Height          =   900
      Index           =   4
      Left            =   6000
      Shape           =   4
      Top             =   3600
      Width           =   1260
   End
   Begin VB.GtkShape Shape1
      BorderStyle     =   1
      FillColor       =   &H0000C000&
      FillStyle       =   7
      Height          =   900
      Index           =   5
      Left            =   7440
      Shape           =   5
      Top             =   3600
      Width           =   1260
   End
   Begin VB.GtkLine Line1
      BorderColor     =   &H00FF0000&
      X1              =   240
      X2              =   8760
      Y1              =   4800
      Y2              =   5700
   End
   Begin VB.GtkLine Line2
      BorderWidth     =   4
      X1              =   8760
      X2              =   240
      Y1              =   4800
      Y2              =   5700
   End
   Begin VB.GtkLine Line3
      BorderStyle     =   3  'Dot
      X1              =   4500
      X2              =   4500
      Y1              =   4700
      Y2              =   9000
   End
End
Attribute VB_Name = "GFiles"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub GtkForm_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "GFiles MouseDown " & Button
End Sub

Private Sub Drive1_Change()
    Tell "Drive1 Change"
End Sub

Private Sub Dir1_Change()
    Tell "Dir1 Change " & Short(Dir1.Path)
    File1.Path = Dir1.Path
End Sub

Private Sub Dir1_Click()
    Tell "Dir1 Click " & Dir1.ListIndex
End Sub

Private Sub File1_PathChange()
    Tell "File1 PathChange " & File1.ListCount
End Sub

Private Sub File1_PatternChange()
    Tell "File1 PatternChange " & File1.Pattern & " " & File1.ListCount
End Sub

Private Sub File1_Click()
    Tell "File1 Click " & File1.FileName
End Sub

Private Sub File1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "File1 MouseDown " & Button & " " & File1.ListIndex
End Sub

Private Sub File1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "File1 MouseUp " & Button & " " & File1.ListIndex
End Sub

Private Sub File1_DblClick()
    Tell "File1 DblClick " & File1.FileName
End Sub
