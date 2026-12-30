VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LiveItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a FormBox knows of a control that lives in the program of LiveDesk.
Option Explicit

Public Id As Long                 ' its number there; 0: it is not there (yet)
Public Sign As String             ' its lines, for LiveDesk
Public IsFresh As Boolean         ' it was just put on the form, and has not made itself yet
Public Around As String           ' what it was told of its surroundings (Ambient)
Public Watched As String          ' the properties whose values are told
Public Wide As Long               ' the size that it was given, in dots
Public High As Long
Public Seen As Boolean            ' it is in view
