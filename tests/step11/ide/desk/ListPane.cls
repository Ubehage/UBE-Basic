VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ListPane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' In the place of the IDE's pane: nothing is shown.
Option Explicit

Public Rows As Long
Public Chosen As Long

Public Property Get Count() As Long
    Count = Rows
End Property

Public Sub BeginRows()
    Rows = 0
End Sub

Public Sub AddRow(ByVal Text As String, Optional ByVal Level As Long, Optional ByVal State As Long, Optional ByVal IconName As String, Optional ByVal Key As String, Optional ByVal Tint As Long = -1, Optional ByVal Buttons As Long)
    Rows = Rows + 1
End Sub

Public Sub EndRows()
End Sub
