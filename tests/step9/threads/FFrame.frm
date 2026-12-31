VERSION 5.00
Begin VB.MDIForm FFrame 
   Caption         =   "Frame"
   ClientHeight    =   6600
   ClientLeft      =   900
   ClientTop       =   900
   ClientWidth     =   9000
   Begin VB.Menu mnuWindow 
      Caption         =   "&Window"
      WindowList      =   -1  'True
      Begin VB.Menu mnuTile 
         Caption         =   "&Tile"
      End
   End
End
Attribute VB_Name = "FFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
