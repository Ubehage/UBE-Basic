VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "TBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mLog As String
Private mTag As String
Private mSize As Long
Private mAny As Variant
Public Event Changed(ByVal What As String, ByRef Cancel As Boolean)
Public Event Done()

Private Sub Class_Initialize()
    mLog = "base-init;"
    mAny = "any" & "thing"
End Sub

Private Sub Class_Terminate()
    TLog.Note "base-term " & mLog & CStr(mAny)
End Sub

Public Property Get Tag() As String
    Tag = mTag
End Property

Public Property Let Tag(ByVal Value As String)
    Dim no As Boolean
    RaiseEvent Changed(Value, no)
    If Not no Then mTag = Value: Resized
    RaiseEvent Done
End Property

Public Property Get Size() As Long
    Size = mSize
End Property

Public Property Let Size(ByVal Value As Long)
    mSize = Value
    Resized
End Property

Public Function Describe(Optional ByVal Pre As String = "<") As String
    Describe = Pre & Kind & ":" & mTag & ":" & mSize
End Function

Friend Function Kind() As String
    Kind = "base"
End Function

Friend Sub Resized()
    Add "base-resized"
End Sub

Friend Sub Add(ByVal s As String)
    mLog = mLog & s & ";"
End Sub

Public Property Get Log() As String
    Log = mLog
End Property
