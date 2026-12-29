VERSION 5.00
Begin VB.Form Mainform 
   Caption         =   "Own names beside the controls"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4800
   LinkTopic       =   "Mainform"
   ScaleHeight     =   2400
   ScaleWidth      =   4800
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Text            =   "a text box"
      Top             =   240
      Width           =   2000
   End
   Begin VB.Frame Frame1 
      Caption         =   "a frame"
      Height          =   1335
      Left            =   2520
      TabIndex        =   1
      Top             =   240
      Width           =   2055
      Begin VB.Label Label1 
         Caption         =   "a label"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   480
         Width           =   1335
      End
   End
   Begin VB.Shape Shape1 
      FillColor       =   &H000000FF&
      FillStyle       =   0  'Solid
      Height          =   735
      Left            =   240
      Top             =   840
      Width           =   1575
   End
   Begin VB.Timer Timer1 
      Interval        =   200
      Left            =   1920
      Top             =   1800
   End
End
Attribute VB_Name = "Mainform"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' A form whose controls have the names of a Type, an Enum, classes and a procedure of the program (README.md).
Option Explicit

Private Sub Form_Load()
    Dim s As Shape, r As VB.Shape, t As TextBox, b As VB.TextBox, f As Font, n As Label
    s.Sides = 3
    Set r = Shape1
    r.Shape = vbShapeOval
    Report "Shape: " & s.Sides & ", " & r.Width & " " & TypeName(Shape1) & " " & (TypeOf Shape1 Is VB.Shape)
    Set t = New TextBox
    t.Text = 12
    Set b = Text1
    b.Text = b.Text & " " & t.Text
    Report "TextBox: " & Text1.Text & ", " & (TypeOf Text1 Is VB.TextBox) & " " & (TypeOf Text1 Is TextBox)
    Set f = New Font
    f.Name = "own"
    Text1.Font.Bold = True
    Report "Font: " & f.Name & ", " & Text1.Font.Bold
    n = lbCold
    Report "Label: " & n & ", " & Label1.Caption
    Me.Caption = Me.Caption & Frame(2)
    Report Me.Caption
End Sub

Private Sub Text1_Change()
    Report "changed: " & Text1.Text
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Text1.Text = "changed"
    Report Controls.Count & " controls, " & Forms.Count & " form"
    ReportsDone
End Sub
