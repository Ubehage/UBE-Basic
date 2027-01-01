VERSION 5.00
Begin VB.Form FOrder
   Caption = "FOrder"
   ClientHeight = 4500
   ClientLeft = 600
   ClientTop = 900
   ClientWidth = 7500
   Begin VB.Label Label1
      Height = 600
      Left = 300
      Top = 300
      Width = 1200
   End
   Begin VB.TextBox Text1
      Height = 600
      Left = 450
      Top = 400
      Width = 1200
   End
   Begin VB.Image Image1
      Height = 600
      Left = 600
      Top = 500
      Width = 1200
   End
   Begin VB.Timer Timer1
      Enabled = 0
      Left = 750
      Top = 600
   End
   Begin VB.Frame Frame1
      Height = 600
      Left = 900
      Top = 700
      Width = 1200
      Begin VB.Label FLabel
         Height = 600
         Left = 1050
         Top = 800
         Width = 1200
      End
      Begin VB.CommandButton FCommand
         Height = 600
         Left = 1200
         Top = 900
         Width = 1200
      End
      Begin VB.Shape FShape
         Height = 600
         Left = 1350
         Top = 1000
         Width = 1200
      End
      Begin VB.TextBox FText
         Height = 600
         Left = 1500
         Top = 1100
         Width = 1200
      End
   End
   Begin VB.Shape Shape1
      Height = 600
      Left = 1650
      Top = 1200
      Width = 1200
   End
   Begin VB.ComboBox Combo1
      Height = 600
      Left = 1800
      Top = 1300
      Width = 1200
   End
   Begin VB.ComboBox Combo2
      Style = 1
      Height = 600
      Left = 1950
      Top = 1400
      Width = 1200
   End
   Begin VB.ComboBox Combo3
      Style = 2
      Height = 600
      Left = 2100
      Top = 1500
      Width = 1200
   End
   Begin VB.DriveListBox Drive1
      Height = 600
      Left = 2250
      Top = 1600
      Width = 1200
   End
   Begin VB.Label Label3
      Index = 0
      Height = 600
      Left = 2400
      Top = 1700
      Width = 1200
   End
   Begin VB.CommandButton Command1
      Index = 0
      Height = 600
      Left = 2550
      Top = 1800
      Width = 1200
   End
   Begin VB.Label Label3
      Index = 1
      Height = 600
      Left = 2700
      Top = 1900
      Width = 1200
   End
   Begin VB.PictureBox Picture1
      Height = 600
      Left = 2850
      Top = 2000
      Width = 1200
      Begin VB.Image PImage
         Height = 600
         Left = 3000
         Top = 2100
         Width = 1200
      End
      Begin VB.CheckBox PCheck
         Height = 600
         Left = 3150
         Top = 2200
         Width = 1200
      End
   End
   Begin VB.Line Line1
      X1 = 0
      X2 = 300
      Y1 = 0
      Y2 = 300
   End
   Begin VB.ListBox List1
      Height = 600
      Left = 3450
      Top = 2400
      Width = 1200
   End
   Begin VB.Menu mnuA
      Caption = "A"
      Begin VB.Menu mnuB
         Caption = "B"
      End
   End
End
Attribute VB_Name = "FOrder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
