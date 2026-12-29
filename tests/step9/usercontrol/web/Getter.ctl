VERSION 5.00
Begin VB.UserControl Getter
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   ScaleHeight     =   600
   ScaleWidth      =   900
End
Attribute VB_Name = "Getter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mSteps As String
Private mMost As LongLong
Private mLast As String
Public Waiting As Long

Public Sub Fetch(ByVal Address As String, ByVal Kind As Long, Optional ByVal Options As Long)
    Waiting = Waiting + 1
    mSteps = "": mLast = ""
    AsyncRead Address, Kind, Address, Options
End Sub

Public Sub Cancel(ByVal Address As String)
    CancelAsyncRead Address
    Waiting = Waiting - 1
End Sub

Public Property Get Steps() As String
    Steps = mSteps
End Property

Private Sub UserControl_AsyncReadProgress(AsyncProp As AsyncProperty)
    Dim t As String
    t = CStr(AsyncProp.StatusCode)
    If AsyncProp.StatusCode = vbAsyncStatusCodeMIMETypeAvailable Then t = t & "=" & AsyncProp.Status
    If Right$(" " & mSteps, Len(t) + 1) <> " " & t Then mSteps = Trim$(mSteps & " " & t)
    If AsyncProp.Target & AsyncProp.AsyncType <> mLast Then mLast = AsyncProp.Target & AsyncProp.AsyncType: mMost = 0
    If AsyncProp.BytesRead < mMost Then Say "FAIL: BytesRead went back"
    mMost = AsyncProp.BytesRead
End Sub

Private Sub UserControl_AsyncReadComplete(AsyncProp As AsyncProperty)
    Dim v As Variant, b() As Byte, t As String, i As Long
    Waiting = Waiting - 1
    On Error Resume Next
    v = AsyncProp.Value
    If Err.Number <> 0 Then
        t = "error " & Hex$(Err.Number) & " " & Err.Description
    ElseIf AsyncProp.AsyncType = vbAsyncTypeFile Then
        t = "a file of " & FileLen(v) & " bytes"
        Kill v
    Else
        b = v
        If UBound(b) > 100 Then
            For i = 0 To UBound(b)
                If b(i) <> i Mod 250 Then Exit For
            Next
            t = UBound(b) + 1 & " bytes, right up to " & i
        Else
            t = """" & StrConv(b, vbUnicode) & """"
        End If
    End If
    On Error GoTo 0
    Say Mid$(AsyncProp.Target, InStr(9, AsyncProp.Target & "/", "/")) & " (" & AsyncProp.BytesRead & " of " & AsyncProp.BytesMax & ", code " & _
        AsyncProp.StatusCode & "): " & t & " [" & mSteps & "]"
End Sub
