VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Store"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' A data source that other programs use: records of this library's own, and what the program gives it.
Option Explicit
Private mMen As New Rows
Private mWomen As New Rows
Private mOther As Object
Private mLog As String
Public Watcher As Object            ' its Note hears when the source is gone

Private Sub Class_Initialize()
    DataMembers.Add "Men"
    DataMembers.Add "Women"
    DataMembers.Add "Other"
    mMen.Add "Adam", 5&, True: mMen.Add "Bob", 6&, False: mMen.Current = 1
    mWomen.Add "Eve", 7&, True: mWomen.Current = 1
End Sub

Private Sub Class_Terminate()
    If Not Watcher Is Nothing Then Watcher.Note "Store is gone"
End Sub

Private Sub Class_GetDataMember(DataMember As String, Data As Object)
    mLog = mLog & "<" & DataMember & ">"
    Select Case LCase$(DataMember)
    Case "women": Set Data = mWomen
    Case "other": Set Data = mOther
    Case "men", "": Set Data = mMen
    Case "self": Set Data = Me
    End Select
End Sub

' The events since the last time.
Public Function TakeLog() As String
    TakeLog = mLog
    mLog = ""
End Function

Public Property Get Men() As Rows
    Set Men = mMen
End Property

Public Sub GoTo1(ByVal Number As Long)
    mMen.Current = Number
    DataMemberChanged "Men"
End Sub

Public Sub Give(ByVal Records As Object)
    Set mOther = Records
    DataMemberChanged "OTHER"
End Sub
