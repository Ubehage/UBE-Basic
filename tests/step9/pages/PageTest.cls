VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PageTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' The test of Pages.vbp, inside an ActiveX DLL or EXE.
Public Function Run(ByVal File As String) As String
    LogName = File
    PagesForm.Show vbModal
    Run = Good & " good, " & Wrong & " wrong"
End Function
