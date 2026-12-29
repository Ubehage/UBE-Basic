Attribute VB_Name = "Report"
' Shared by every measuring project. The program writes one line per measured expression to
' results.txt in its own folder. (Compiled by UBE, with UBE = -1 in CondComp, it writes to the console.)
'
' Pattern, with On Error Resume Next active in the caller:
'     Err.Clear: X = Empty: X = <expression>: R "<expression>", X
' If the expression fails, VB6 skips the assignment, Err keeps the error, and R reports it.
Option Explicit

Private Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
Private FileNo As Integer

Public Sub OpenReport()
#If UBE = 5 Then
    Console.Show
#Else
    FileNo = FreeFile
    Open App.Path & "\results.txt" For Output As #FileNo
    Print #FileNo, "# VB6 measuring run " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & _
        ", LCID " & GetUserLcid() & ", " & App.EXEName
#End If
End Sub

Public Sub CloseReport()
#If UBE <> 5 Then
    Print #FileNo, "# end"
    Close #FileNo
#End If
End Sub

Private Sub Out(ByVal Text As String)
#If UBE = 5 Then
    Console.WriteLine Text
#Else
    Print #FileNo, Text
#End If
End Sub

' One line of free text (a heading or a note).
Public Sub Note(ByVal Text As String)
    Out "## " & Text
End Sub

' Reports the value V, or the pending error, for the expression written as Name.
Public Sub R(ByVal Name As String, V As Variant)
    Dim e As Long, d As String
    e = Err.Number: d = Err.Description
    Err.Clear
    If e <> 0 Then
        Out Name & " -> error " & e & " (" & d & ")"
    Else
        Out Name & " -> " & Show(V)
    End If
End Sub

' Type and value, with strings shown so that every character is visible.
Public Function Show(V As Variant) As String
    On Error Resume Next
    Dim s As String, i As Long
    If IsObject(V) Then
        If V Is Nothing Then Show = "Object Nothing" Else Show = "Object " & TypeName(V)
        Exit Function
    End If
    If IsArray(V) Then
        s = TypeName(V) & " (" & LBound(V) & " To " & UBound(V) & ")"
        Show = s
        Exit Function
    End If
    Select Case VarType(V)
    Case vbEmpty: Show = "Empty"
    Case vbNull: Show = "Null"
    Case vbString: Show = "String " & Quote(CStr(V))
    Case vbError: Show = "Error " & CLng(V)
    Case Else: Show = TypeName(V) & " " & CStr(V)
    End Select
End Function

' A string in quotes; characters outside printable ASCII are written as [hhhh].
Public Function Quote(ByVal S As String) As String
    Dim i As Long, c As Long, out As String
    out = """"
    For i = 1 To Len(S)
        c = AscW(Mid$(S, i, 1)) And &HFFFF&
        If c < 32 Or c > 126 Then
            out = out & "[" & Right$("000" & Hex$(c), 4) & "]"
        Else
            out = out & Mid$(S, i, 1)
        End If
    Next
    Quote = out & """ (len " & Len(S) & ")"
End Function

Private Function GetUserLcid() As Long
    GetUserLcid = GetUserDefaultLCID()
End Function
