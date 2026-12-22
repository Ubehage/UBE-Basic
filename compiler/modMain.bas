Attribute VB_Name = "modMain"
'The compiler's start: reads the command line, checks the source and output files, and compiles.
'Portable: everything that talks to the operating system is in modHost.
Option Explicit

Public Const UBE_VERSION As String = "0.0.297"   'keep equal to MajorVer/MinorVer/RevisionVer in UBE.vbp

'Exit codes of ube.exe.
Public Const EXIT_COMPILED As Long = 0         'the program was made
Public Const EXIT_SOURCE_REJECTED As Long = 1  'the source has an error; the message says where
Public Const EXIT_CANNOT_RUN As Long = 2       'wrong arguments, or a file cannot be read or written
Public Const EXIT_INTERNAL_ERROR As Long = 3   'a fault in UBE itself

'Starts the compiler and ends the process with its exit code. A fault in UBE itself becomes a message.
Sub Main()
  Dim Arguments() As String
  Dim ArgumentCount As Long
  Dim ExitCode As Long
  Dim FaultNumber As Long
  Dim FaultText As String

  On Error GoTo InternalError
  LoadUnicodeTables
  ArgumentCount = HostGetArguments(Arguments)
  ExitCode = Compile(Arguments, ArgumentCount)
  'On Linux a compile that ran out of memory is started once more when more memory has become free since (0.0.297).
  HostRetryCompile ExitCode
  HostExit ExitCode
  Exit Sub

InternalError:
  FaultNumber = Err.Number
  FaultText = Err.Description
  Resume ReportFault
ReportFault:
  On Error Resume Next
  HostWriteError "Internal error " & CStr(FaultNumber) & " in UBE: " & FaultText
  HostExit EXIT_INTERNAL_ERROR
End Sub

'Checks the arguments and files, then compiles the source into the output program. Returns an exit code. The
'arguments: the source and the program, after them in any order -target and the system the program is for
'(windows or linux; the compiler's own system when it is left out) and -whole-library (every procedure of the
'library is read, checked and written into the program, not only those it calls: how the tests find a fault in
'one no program calls yet, 0.0.276); for the tests too, -string-constant-limit <characters> and -windows-strings-limit
'<bytes> lower those two limits (modCheck, modEmit), so their refusals are reached with little memory (0.0.295).
Private Function Compile(Arguments() As String, ByVal ArgumentCount As Long) As Long
  Dim SourcePath As String
  Dim OutputPath As String
  Dim Problem As String
  Dim Target As Long
  Dim WholeLibrary As Boolean
  Dim Index As Long
  Dim Wrong As Boolean
  Dim Largest As Double
  Dim Value As Double

  'This compile's waits for files other programs hold start afresh (the host keeps them per compile).
  HostNewCompile
  Target = TargetOfName(HostDefaultTarget())
  Index = 2
  Do While ((Index < ArgumentCount) And Not Wrong)
    If (Arguments(Index) = "-target") Then
      If (Index = (ArgumentCount - 1)) Then
        HostWriteError "Error: -target needs the system the program is for after it: windows or linux."
        Compile = EXIT_CANNOT_RUN
        Exit Function
      End If
      Target = TargetOfName(Arguments(Index + 1))
      If (Target = 0) Then
        HostWriteError "Error: The system " & Quoted(Arguments(Index + 1)) & " after -target is not one UBE makes programs for; it takes windows or linux."
        Compile = EXIT_CANNOT_RUN
        Exit Function
      End If
      Index = (Index + 2)
    ElseIf (Arguments(Index) = "-whole-library") Then
      WholeLibrary = True
      Index = (Index + 1)
    ElseIf ((Arguments(Index) = "-string-constant-limit") Or (Arguments(Index) = "-windows-strings-limit")) Then
      'For the tests: a lower limit, so its refusal is reached without the memory the real one takes (0.0.295).
      If (Arguments(Index) = "-string-constant-limit") Then Largest = 2147483642# Else Largest = 2147483648#
      Value = -1
      If (Index < (ArgumentCount - 1)) Then Value = WholeArgument(Arguments(Index + 1), Largest)
      If (Value < 0) Then
        If (Arguments(Index) = "-string-constant-limit") Then
          HostWriteError "Error: -string-constant-limit needs a number of characters after it, from 1 to 2147483642."
        Else
          HostWriteError "Error: -windows-strings-limit needs a number of bytes after it, from 1 to 2147483648."
        End If
        Compile = EXIT_CANNOT_RUN
        Exit Function
      End If
      If (Arguments(Index) = "-string-constant-limit") Then SetStringConstantLimit CLng(Value) Else SetWindowsStringsLimit Value
      Index = (Index + 2)
    Else
      Wrong = True
    End If
  Loop
  If ((ArgumentCount < 2) Or Wrong) Then
    HostWriteError "UBE " & UBE_VERSION & ": a compiler for the language of Visual Basic 6."
    HostWriteError "Usage: ube <source file or project (.UBE)> <output program> [-target windows|linux] [-whole-library]"
    Compile = EXIT_CANNOT_RUN
    Exit Function
  End If
  SourcePath = Arguments(0)
  OutputPath = Arguments(1)

  Problem = CheckSourceFile(SourcePath)
  If (Len(Problem) = 0) Then Problem = CheckOutputFile(OutputPath)
  If (Len(Problem) > 0) Then
    HostWriteError "Error: " & Problem
    Compile = EXIT_CANNOT_RUN
    Exit Function
  End If

  Compile = CompileProgram(SourcePath, OutputPath, Target, WholeLibrary)
End Function

'Returns the whole number an argument writes in decimal digits (nothing else), from 1 to Largest, or -1 when it is none.
Private Function WholeArgument(ByVal Text As String, ByVal Largest As Double) As Double
  Dim Index As Long
  Dim Value As Double

  WholeArgument = -1
  If ((Len(Text) = 0) Or (Len(Text) > 12)) Then Exit Function
  For Index = 1 To Len(Text)
    If ((Mid$(Text, Index, 1) < "0") Or (Mid$(Text, Index, 1) > "9")) Then Exit Function
    Value = ((Value * 10#) + CDbl(AscW(Mid$(Text, Index, 1)) - 48))
  Next Index
  If ((Value < 1#) Or (Value > Largest)) Then Exit Function
  WholeArgument = Value
End Function

'Returns why the source file cannot be compiled, or "" when it can be read and is not empty.
Private Function CheckSourceFile(ByVal Path As String) As String
  Dim ErrorCode As Long
  Dim FileIsEmpty As Boolean

  If (Len(Path) = 0) Then
    CheckSourceFile = "The name of the source file is empty."
    Exit Function
  End If
  Select Case HostPathKind(Path)
    Case PATH_MISSING
      CheckSourceFile = "The source file " & Quoted(Path) & " does not exist."
      Exit Function
    Case PATH_FOLDER
      CheckSourceFile = "The source " & Quoted(Path) & " is a folder, not a file."
      Exit Function
  End Select
  ErrorCode = HostCheckReadable(Path, FileIsEmpty)
  If (ErrorCode <> 0) Then
    CheckSourceFile = "The source file " & Quoted(Path) & " cannot be read: " & HostErrorText(ErrorCode)
  ElseIf FileIsEmpty Then
    CheckSourceFile = "The source file " & Quoted(Path) & " is empty."
  End If
End Function

'Returns why the output program cannot be written, or "" when it can.
Private Function CheckOutputFile(ByVal Path As String) As String
  Dim ErrorCode As Long

  If (Len(Path) = 0) Then
    CheckOutputFile = "The name of the output program is empty."
    Exit Function
  End If
  If (HostPathKind(Path) = PATH_FOLDER) Then
    CheckOutputFile = "The output " & Quoted(Path) & " is a folder, not a file."
    Exit Function
  End If
  ErrorCode = HostCheckWritable(Path)
  If (ErrorCode <> 0) Then
    CheckOutputFile = "The output program " & Quoted(Path) & " cannot be written: " & HostFileErrorText(ErrorCode)
  End If
End Function

'Returns the text in double quotes, for names in messages.
Private Function Quoted(ByVal Text As String) As String
  Quoted = """" & Text & """"
End Function
