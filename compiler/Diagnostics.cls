VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Diagnostics"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The compile errors of one piece of work (one module's parsing, one module's code). Each worker has its
' own, so threads never write to the same list; the driver prints them in module order.
Option Explicit

Private mText() As String
Private mWarning() As String
Private mWarnings As Long
Private mCount As Long

Private Sub Class_Initialize()
    ReDim mText(0 To 15)
    ReDim mWarning(0 To 15)
End Sub

Public Sub Add(ByVal FileName As String, ByVal LineNo As Long, ByVal Message As String)
    FindCopyPlace FileName, LineNo
    AddText FileName & "(" & CStr(LineNo) & "): error: " & LibraryNames(Replace(Replace(Message, STD_MARK, ""), PROC_MARK, ""))
End Sub

' "^library^name" (the marked names of type libraries) as library.name.
Private Function LibraryNames(ByVal Text As String) As String
    Dim k As Long, e As Long, i As Long
    k = InStr(Text, COM_MARK)
    Do While k > 0
        e = InStr(k + 1, Text, COM_MARK)
        If e = 0 Then Exit Do
        For i = k + 1 To e - 1
            If InStr(" ,;()""'", Mid$(Text, i, 1)) > 0 Then Exit For
        Next
        If i = e And e > k + 1 Then
            Text = Left$(Text, k - 1) & Mid$(Text, k + 1, e - k - 1) & "." & Mid$(Text, e + 1)
        End If
        k = InStr(k + 1, Text, COM_MARK)
    Loop
    LibraryNames = Text
End Function

' The same for a line of a project file, Place: "file(line)".
Public Sub AddAt(ByVal Place As String, ByVal Message As String)
    AddText Place & ": error: " & Message
End Sub

Public Sub WarnAt(ByVal Place As String, ByVal Message As String)
    AddWarning Place & ": warning: " & Message
End Sub

' Something to tell that does not stop the program from being made.
Public Sub Warn(ByVal FileName As String, ByVal LineNo As Long, ByVal Message As String)
    FindCopyPlace FileName, LineNo
    AddWarning FileName & "(" & CStr(LineNo) & "): warning: " & Message
End Sub

Private Sub AddWarning(ByVal Text As String)
    If mWarnings > UBound(mWarning) Then ReDim Preserve mWarning(0 To mWarnings * 2)
    mWarning(mWarnings) = Text
    mWarnings = mWarnings + 1
End Sub

' The same error is listed once (a wrong constant is found again by every procedure that uses it).
Private Sub AddText(ByVal Text As String)
    Dim i As Long
    For i = 0 To mCount - 1
        If mText(i) = Text Then Exit Sub
    Next
    If mCount > UBound(mText) Then ReDim Preserve mText(0 To UBound(mText) * 2 + 1)
    mText(mCount) = Text
    mCount = mCount + 1
End Sub

' Adds every error of Other after these.
Public Sub AddAll(ByVal Other As Diagnostics)
    Dim i As Long
    For i = 0 To Other.Count - 1
        AddText Other.Item(i)
    Next
    For i = 0 To Other.Warnings - 1
        AddWarning Other.Warning(i)
    Next
End Sub

' They are shown once.
Public Sub ForgetWarnings()
    mWarnings = 0
End Sub

Public Property Get Warnings() As Long
    Warnings = mWarnings
End Property

Public Property Get Warning(ByVal i As Long) As String
    Warning = mWarning(i)
End Property

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Item(ByVal i As Long) As String
    Item = mText(i)
End Property
