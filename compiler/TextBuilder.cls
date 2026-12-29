VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TextBuilder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Builds a long text by appending, without copying it all at each step.
Option Explicit

Private mBuf As String
Private mLen As Long

Private Sub Class_Initialize()
    mBuf = Space$(65536)
End Sub

Public Sub Append(ByVal Text As String)
    Dim n As Long
    n = Len(Text)
    If n = 0 Then Exit Sub
    Do While mLen + n > Len(mBuf)
        mBuf = mBuf & Space$(Len(mBuf))
    Loop
    Mid$(mBuf, mLen + 1, n) = Text
    mLen = mLen + n
End Sub

Public Sub AppendLine(ByVal Text As String)
    Append Text & vbLf
End Sub

Public Property Get Length() As Long
    Length = mLen
End Property

Public Function ToText() As String
    ToText = Left$(mBuf, mLen)
End Function

Public Sub Clear()
    mLen = 0
End Sub
