VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Ear"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents B As BindingCollection
Attribute B.VB_VarHelpID = -1
Private Sub B_Error(ByVal Error As Long, ByVal Description As String, ByVal Binding As MSBind.Binding, fCancelDisplay As Boolean)
    Dim k As String
    On Error Resume Next
    k = Binding.PropertyName
    Say "      event Error " & Error & " [" & Description & "] " & k & " " & fCancelDisplay
    fCancelDisplay = True
End Sub
