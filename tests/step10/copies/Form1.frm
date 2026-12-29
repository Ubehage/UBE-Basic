VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "copies"
   ClientHeight    =   1500
   ClientWidth     =   4000
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label Label1
      Caption         =   "label"
      Height          =   255
      Left            =   240
      Top             =   1320
      Width           =   2000
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   240
      Text            =   "from the form file"
      Top             =   240
      Width           =   2000
   End
   Begin VB.TextBox Text2 
      Height          =   375
      Left            =   240
      Text            =   "second"
      Top             =   840
      Width           =   2000
   End
End
Attribute VB_Name = "Form1"
Attribute VB_PredeclaredId = True
Option Explicit

Private Sub Form_Load()
    Dim k As Control, t As TextBox, o As Object
    Report Text1.Text
    Text1.Text = "early"
    Report Text1.Text
    Set o = Text1: o.Text = "late": Report o.Text
    Set k = Text1: k.Text = "as control": Report k.Text
    ' only the helper PutSize is changed: 300 twips further to the right, by all members that use it
    Text1.Move 300: Report Text1.Left
    Set k = Text2: k.Move 360: Report Text2.Left
    o.Left = 900: Report Text1.Left
    CallByName Text2, "Left", vbLet, 600: Report Text2.Left
    Text2.SelText = "x": Report Text2.Text
    With Text2: .Text = "with": Report .Text: End With
    Me.Move 1: Report Caption: Caption = "again": Move 1: Report Me.Caption
    Dim frm As Object: Set frm = Me: Caption = "x": frm.Move 5: Report Caption
    Text2 = "default": Report Text2
    Set o = Text1: o = "late default": Report Text1: Report o
    Set o = Label1: o = "a class without a copy": Report o
    CallByName Text2, "Text", vbLet, "by name": Report Text2
End Sub

Private Sub Text1_Change()
    Report "changed " & Text1
End Sub
