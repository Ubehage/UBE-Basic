Attribute VB_Name = "IdeMain"
' The start of the IDE, and what the user has chosen under Tools, Options.
Option Explicit

Public Const IDE_NAME As String = "UBE"

Public Work As Session

Public OptMembers As Boolean             ' the list after a dot
Public OptParams As Boolean              ' the parameters of a call
Public OptTips As Boolean                ' values at the mouse in break mode
Public OptSyntaxBox As Boolean           ' Auto Syntax Check: a message box when the cursor leaves a line that is wrong
Public OptDeclare As Boolean             ' Require Variable Declaration
Public OptNumbers As Boolean
Public OptMap As Boolean                 ' the code overview at the right of the text
Public OptDark As Boolean
Public OptGrid As Boolean                ' forms: the grid is shown
Public OptAlign As Boolean               ' ... and new places are on it
Public OptGridX As Long                  ' twips
Public OptGridY As Long
Public OptTab As Long
Public OptFace As String
Public OptPoints As Single
Public OptTrap As Long                   ' DebugErrorMode
Public OptSaveFirst As Long              ' when a program starts: 0 nothing is saved, 1 ask, 2 save
Public OptPrompt As Boolean              ' when the IDE starts: the dialog New Project, else a Standard EXE at once

Public Sub Main()
    If Left$(CommandText(), 5) = "-ube " Then RunCommand Mid$(CommandText(), 6): Exit Sub
    Set Work = New Session
    LoadOptions
    PickTheme OptDark
    MainWindow.Show
    MainWindow.Begin1 CommandText()
End Sub

Private Function Kept(ByVal Key As String, ByVal Default As Long) As Long
    Kept = Val(GetSetting("UBE", "Options", Key, CStr(Default)))
End Function

Public Sub LoadOptions()
    OptMembers = Kept("Members", 1) <> 0
    OptParams = Kept("Parameters", 1) <> 0
    OptTips = Kept("Tips", 1) <> 0
    OptSyntaxBox = Kept("SyntaxBox", 0) <> 0
    OptDeclare = Kept("Declare", 1) <> 0
    OptNumbers = Kept("Numbers", 1) <> 0
    OptMap = Kept("Overview", 1) <> 0
    OptDark = Kept("Dark", 0) <> 0
    OptGrid = Kept("Grid", 1) <> 0: OptAlign = Kept("Align", 1) <> 0
    OptGridX = Kept("GridWidth", 120): OptGridY = Kept("GridHeight", 120)
    If OptGridX < 30 Or OptGridX > 2880 Then OptGridX = 120
    If OptGridY < 30 Or OptGridY > 2880 Then OptGridY = 120
    OptTab = Kept("Tab", 4)
    If OptTab < 1 Or OptTab > 32 Then OptTab = 4
    OptTrap = Kept("Trap", 1)
    OptSaveFirst = Kept("SaveFirst", 0)
    OptPrompt = Kept("Prompt", 1) <> 0
    OptFace = GetSetting("UBE", "Options", "Face", CODE_FACE)
    OptPoints = Val(GetSetting("UBE", "Options", "Points", Replace(CStr(CODE_POINTS), ",", ".")))
    If OptPoints < 5 Or OptPoints > 48 Then OptPoints = CODE_POINTS
End Sub

Public Sub SaveOptions()
    Keep "Members", OptMembers: Keep "Parameters", OptParams: Keep "Tips", OptTips: Keep "SyntaxBox", OptSyntaxBox
    Keep "Declare", OptDeclare: Keep "Numbers", OptNumbers: Keep "Overview", OptMap: Keep "Dark", OptDark: Keep "Tab", OptTab
    Keep "Trap", OptTrap: Keep "SaveFirst", OptSaveFirst: Keep "Prompt", OptPrompt
    Keep "Grid", OptGrid: Keep "Align", OptAlign: Keep "GridWidth", OptGridX: Keep "GridHeight", OptGridY
    SaveSetting "UBE", "Options", "Face", OptFace
    SaveSetting "UBE", "Options", "Points", Trim$(Str$(OptPoints))
End Sub

Private Sub Keep(ByVal Key As String, ByVal Value As Long)
    SaveSetting "UBE", "Options", Key, CStr(Value)
End Sub

' Every event of the IDE's windows ends here when there is an error in the IDE itself: it says so once and goes on, so that no text is lost.
Public Sub Oops(ByVal Where As String)
    Static said As String
    Dim what As String
    what = Where & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    MainWindow.KeepNow
    If InStr(said, "|" & what & "|") > 0 Then MainWindow.Say "Error in the IDE (" & what & ")": Exit Sub
    said = said & "|" & what & "|"
    MsgBox "There was an error in the IDE itself (" & what & ")." & vbCrLf & vbCrLf & "Your texts are still here. Please report it.", vbExclamation, IDE_NAME
End Sub
