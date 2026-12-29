VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ArrItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' An object kept in arrays: Terminate shows when an array lets it go.
Public Name As String
Public Child As ArrItem
Public Sub Show()
    Console.WriteLine "item " & Name
End Sub
Private Sub Class_Terminate()
    ItemsGone = ItemsGone + 1
    If Not Quiet Then Console.WriteLine "bye " & Name
End Sub
