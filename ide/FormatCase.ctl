VERSION 5.00
Begin VB.UserControl FormatCase 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   300
   InvisibleAtRuntime=   -1  'True
   PropertyPages   =   "FormatCase.ctx":0000
   ScaleHeight     =   300
   ScaleWidth      =   300
End
Attribute VB_Name = "FormatCase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Holds the DataFormat of the controls in the designer while the standard property page for data formats is open; UBECore has that page.
Option Explicit

Public Event Applied()                    ' OK or Apply: DataFormat is another one
Private mFormat As StdDataFormat

Public Property Get DataFormat() As StdDataFormat
    Set DataFormat = mFormat
End Property

Public Property Set DataFormat(ByVal NewFormat As StdDataFormat)
    Set mFormat = NewFormat
    RaiseEvent Applied
End Property

' The one to begin with.
Public Sub Take(ByVal First As StdDataFormat)
    Set mFormat = First
End Sub
