VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DdeSource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A form whose LinkMode is vbLinkSource (compiler/DESIGN.md "DDE"): other programs get the values of its controls under App.Title and LinkTopic.
Option Explicit

Public FormAddress As LongLong
Public IsOpen As Boolean          ' LinkMode is 1

Private mWindow As LongLong       ' hears the calls
Private mTalks As Collection      ' the DdeTalks
Private mAsking As Boolean        ' LinkOpen runs

Friend Sub Start(ByVal FormAt As LongLong)
    FormAddress = FormAt
    Set mTalks = New Collection
    mWindow = EndWindow(2, ObjPtr(Me))
End Sub

Private Sub Class_Terminate()
    Finish
End Sub

' The form is unloaded: nobody is told in this program.
Friend Sub Finish()
    If mWindow <> 0 Then
        Win32.SetWindowLongPtrW mWindow, -21, 0
        Win32.DestroyWindow mWindow
        mWindow = 0
    End If
    EndAll False
    FormAddress = 0
End Sub

Friend Sub EndAll(ByVal Tells As Boolean)
    Dim t As DdeTalk, no As Integer
    Do While mTalks.Count > 0
        Set t = mTalks(1)
        mTalks.Remove 1
        t.HangUp
        If Tells Then FormObject(FormAddress).LinkSays 2, "", no
    Loop
End Sub

' Another program looks for Application and Topic (atoms; 0: any).
Friend Sub Called(ByVal Client As LongLong, ByVal Application As Long, ByVal Topic As Long)
    Dim f As Form, t As DdeTalk, no As Integer
    Set f = FormObject(FormAddress)
    If Application <> 0 Then If StrComp(AtomText(Application), AppTitle(), vbTextCompare) <> 0 Then Exit Sub
    If Topic <> 0 Then If StrComp(AtomText(Topic), f.LinkTopic, vbTextCompare) <> 0 Then Exit Sub
    If Not IsOpen Then f.LinkSays 3, vbDDESourceClosed, no: Exit Sub
    If mAsking Or f.LinkTopic = "" Then Exit Sub
    mAsking = True
    f.LinkSays 1, "", no
    mAsking = False
    If no <> 0 Or Not IsOpen Or mWindow = 0 Then Exit Sub
    Set t = New DdeTalk
    t.Start Me, Client
    mTalks.Add t
    DdeAnswer Client, t.Window, AppTitle(), f.LinkTopic
End Sub

Friend Sub Forget(ByVal T As DdeTalk)
    Dim i As Long
    For i = mTalks.Count To 1 Step -1
        If mTalks(i) Is T Then mTalks.Remove i
    Next
End Sub

Friend Sub Altered(ByVal At As LongLong)
    Dim t As DdeTalk
    For Each t In mTalks
        t.Altered At
    Next
End Sub
