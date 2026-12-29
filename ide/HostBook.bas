Attribute VB_Name = "HostBook"
' The ActiveX controls that a project names in its Object lines, for the toolbox.
Option Explicit

Private mLine() As String            ' the values of the Object lines that were looked at,
Private mTools() As String           ' and the controls in each: "Library.Class|..."
Private mCount As Long

' "Library.Class|..." of all of them.
Public Function HostTools(ByVal Project As ProjectDoc) As String
    Dim w() As String, k As Long
    w = Split(Project.Values("Object"), vbLf)
    For k = 0 To UBound(w)
        If w(k) <> "" Then HostTools = HostTools & ToolsOf(Project, w(k))
    Next
    If HostTools <> "" Then HostTools = Left$(HostTools, Len(HostTools) - 1)
End Function

Private Function ToolsOf(ByVal Project As ProjectDoc, ByVal Line As String) As String
    Dim k As Long, t As ComTypes
    For k = 0 To mCount - 1
        If mLine(k) = Project.Folder & "|" & Line Then ToolsOf = mTools(k): Exit Function
    Next
    On Error Resume Next
    Set t = New ComTypes
    t.Folder = Project.Folder
    t.ForLinux = (PathSeparator() = "/")
    t.AddHost Line, ""
    ToolsOf = t.HostClasses()
    On Error GoTo 0
    ReDim Preserve mLine(0 To mCount): ReDim Preserve mTools(0 To mCount)
    mLine(mCount) = Project.Folder & "|" & Line: mTools(mCount) = ToolsOf
    mCount = mCount + 1
End Function

' The line at the top of a form that uses the control Class of a library; "" for another control.
Public Function HostLine(ByVal Project As ProjectDoc, ByVal Class As String) As String
    Dim w() As String, k As Long, p As Long
    w = Split(Project.Values("Object"), vbLf)
    For k = 0 To UBound(w)
        If w(k) <> "" Then
            If InStr("|" & ToolsOf(Project, w(k)), "|" & Class & "|") > 0 Then
                p = InStr(w(k), ";")
                HostLine = "Object = """ & Trim$(Left$(w(k), p - 1)) & """; """ & Trim$(Mid$(w(k), p + 1)) & """"
                Exit Function
            End If
        End If
    Next
End Function
