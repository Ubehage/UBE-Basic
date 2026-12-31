VERSION 5.00
Begin VB.UserControl Spot 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   Palette         =   "Spot.ctx":0000
   PaletteMode     =   4  'None
   ScaleHeight     =   600
   ScaleWidth      =   900
End
Attribute VB_Name = "Spot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Property Get Seven() As Long
    Seven = 7
End Property

Public Sub Look(ByVal F As Form)
    Check "UserControl: Palette of the file", UserControl.Palette.Type, 1
    Check "UserControl: PaletteMode of the file", UserControl.PaletteMode, 4
    Check "ContainerHwnd", UserControl.ContainerHwnd = F.hWnd, True
    Check "Ambient.Palette, halftone", Ambient.Palette Is Nothing, False
    Check "Ambient.Palette, its type", Ambient.Palette.Type, 0
    F.PaletteMode = 2
    Check "Ambient.Palette, custom", Ambient.Palette.Type, 0
    UserControl.PaletteMode = 3
    Check "UserControl: PaletteMode 3", UserControl.PaletteMode, 3
    On Error Resume Next
    UserControl.PaletteMode = 5
    Failed "UserControl: PaletteMode 5", 380
    F.Tag = Ambient.Nonesuch
    Failed "an unknown name of Ambient", 445
End Sub
