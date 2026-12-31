VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ErrObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's ErrObject (vb6-lang/14-interaction-info-errors.md "Err (function) and the ErrObject class").
' It keeps nothing itself: every member reads or changes the error of the thread that calls it, which
' lives in that thread's block. So one object serves the whole program (Information.Err).
Option Explicit

Public Property Get Number() As Long
Attribute Number.VB_UserMemId = 0
    Number = ErrNumber()
End Property

Public Property Let Number(ByVal Value As Long)
    ErrNumberLet Value
End Property

Public Property Get Description() As String
    Description = ErrDescription()
End Property

Public Property Let Description(ByVal Value As String)
    ErrDescriptionLet Value
End Property

Public Property Get Source() As String
    Source = ErrSource()
End Property

Public Property Let Source(ByVal Value As String)
    ErrSourceLet Value
End Property

Public Property Get HelpFile() As String
    HelpFile = ErrHelpFile()
End Property

Public Property Let HelpFile(ByVal Value As String)
    ErrHelpFileLet Value
End Property

Public Property Get HelpContext() As Long
    HelpContext = ErrHelpContext()
End Property

Public Property Let HelpContext(ByVal Value As Long)
    ErrHelpContextLet Value
End Property

Public Property Get LastDllError() As Long
Attribute LastDllError.VB_Ext_KEY = "Let", "450"
    LastDllError = ErrLastDllError()
End Property

' Number 0 and numbers above 65535 give error 5, as in VB6. A left-out Description is the error's own text.
Public Sub Raise(ByVal Number As Long, Optional ByVal Source As Variant, Optional ByVal Description As Variant, _
    Optional ByVal HelpFile As Variant, Optional ByVal HelpContext As Variant)
    Dim s As String, d As String, h As String, x As Long
    If Not IsMissing(Source) Then s = Source
    If Not IsMissing(Description) Then d = Description
    If Not IsMissing(HelpFile) Then h = HelpFile
    If Not IsMissing(HelpContext) Then x = HelpContext
    ErrRaise Number, s, d, h, x, Not IsMissing(Description), Not IsMissing(HelpContext)
End Sub

Public Sub Clear()
    ErrClearMethod
End Sub
