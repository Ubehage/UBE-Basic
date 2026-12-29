VERSION 5.00
Begin VB.Form F1
   Caption = "Many"
   ClientHeight = 4000
   ClientWidth = 6000
   ScaleHeight = 4000
   ScaleWidth = 6000
   Begin VB.ListBox L1
      Height = 3500
      Left = 100
      Sorted = -1  'True
      Top = 100
      Width = 2500
   End
   Begin VB.ComboBox C1
      Height = 315
      Left = 2800
      Sorted = -1  'True
      Style = 2
      Top = 100
      Width = 2500
   End
End
Attribute VB_Name = "F1"
Attribute VB_PredeclaredId = True
Option Explicit
