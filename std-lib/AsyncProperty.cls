VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AsyncProperty"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What AsyncReadProgress and AsyncReadComplete tell (vb6-lang/23-components.md "AsyncRead").
Option Explicit

Private mJob As Download
Private mNote As DownloadNote
Private mIsDone As Boolean

Friend Sub Start(ByVal Job As Download, Note As DownloadNote, ByVal IsDone As Boolean)
    Set mJob = Job
    mNote = Note
    mIsDone = IsDone
End Sub

' What was read; Empty until all of it is there. The error of a transfer that failed comes here.
Public Property Get Value() As Variant
Attribute Value.VB_UserMemId = 0
    If Not mIsDone Then Exit Property
    If mJob.Kind = vbAsyncTypePicture Then Set Value = mJob.Picture() Else Value = mJob.Content()
End Property

Public Property Get AsyncType() As Long
    AsyncType = mJob.Kind
End Property

Public Property Get PropertyName() As String
    PropertyName = mJob.Name
End Property

Public Property Get Target() As String
    Target = mJob.Target
End Property

Public Property Get BytesRead() As LongLong
    BytesRead = mNote.Got
End Property

' How many there will be, 0 when that is not known.
Public Property Get BytesMax() As LongLong
    BytesMax = mNote.Size
End Property

Public Property Get Status() As String
    Status = mNote.Text
End Property

Public Property Get StatusCode() As Long
    StatusCode = mNote.Code
End Property
