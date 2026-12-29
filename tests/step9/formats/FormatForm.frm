VERSION 5.00
Begin VB.Form FormatForm 
   Caption         =   "Formats"
   ClientHeight    =   2700
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   ScaleHeight     =   2700
   ScaleWidth      =   6000
   Begin Formats.Giver Giver1 
      Height          =   345
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2700
   End
   Begin VB.TextBox Text1 
      DataField       =   "Points"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      DataSource      =   "Giver1"
      Height          =   345
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   2700
   End
   Begin VB.TextBox Text2 
      DataField       =   "Active"
      BeginProperty DataFormat 
         Type            =   5
         Format          =   ""
         HaveTrueFalseNull=   1
         TrueValue       =   "Yes"
         FalseValue      =   "No"
         NullValue       =   "None"
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      DataSource      =   "Giver1"
      Height          =   345
      Left            =   120
      TabIndex        =   2
      Top             =   1020
      Width           =   2700
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Active"
      DataField       =   "Active"
      BeginProperty DataFormat 
         Type            =   4
         Format          =   ""
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      DataSource      =   "Giver1"
      Height          =   345
      Left            =   120
      TabIndex        =   3
      Top             =   1440
      Width           =   2700
   End
   Begin VB.Label Label1 
      DataField       =   "Name"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "d MMMM yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      DataSource      =   "Giver1"
      Height          =   345
      Left            =   120
      TabIndex        =   4
      Top             =   1860
      Width           =   2700
   End
   Begin VB.TextBox Free 
      Height          =   345
      Left            =   3000
      TabIndex        =   5
      Top             =   600
      Width           =   2700
   End
   Begin Formats.Plate Plate1 
      BeginProperty DataBindings {BDC217C8-ED16-11CD-956C-0000C04E4C0A} 
         NumBindings     =   1
         BeginProperty DataBinding1 {BDC217C7-ED16-11CD-956C-0000C04E4C0A} 
            PropertyName    =   "Caption"
            DataField       =   "Points"
            DataSource      =   "Giver1"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.0000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
         EndProperty
      EndProperty
      Height          =   345
      Left            =   3000
      TabIndex        =   6
      Top             =   1020
      Width           =   2700
   End
   Begin Formats.Plate Plate2 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "000"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      DataField       =   "Points"
      DataSource      =   "Giver1"
      Height          =   345
      Left            =   3000
      TabIndex        =   7
      Top             =   1440
      Width           =   2700
   End
   Begin VB.Timer Opener 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   3000
      Top             =   1980
   End
   Begin VB.Timer Driver 
      Interval        =   700
      Left            =   3600
      Top             =   1980
   End
End
Attribute VB_Name = "FormatForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public WithEvents Fmt As StdDataFormat
Public Given As Variant               ' what the events give, Empty: nothing
Private mStep As Long
Private mClosed As Boolean

Private Sub Fmt_Changed()
    Tell "Changed"
End Sub

Private Sub Fmt_Format(ByVal DataValue As StdFormat.StdDataValue)
    Tell "Format " & TypeName(DataValue.Value) & " " & DataValue.TargetObject.Name
    If Not IsEmpty(Given) Then DataValue.Value = Given
End Sub

Private Sub Fmt_UnFormat(ByVal DataValue As StdFormat.StdDataValue)
    Tell "UnFormat " & DataValue & " " & DataValue.TargetObject.Name
    If Not IsEmpty(Given) Then DataValue = Given
End Sub

' The dialog is modal: this timer opens it, and the other one goes on meanwhile.
Private Sub Opener_Timer()
    Opener.Enabled = False
    mClosed = False
    Plate1.ShowPropertyPages
    mClosed = True
End Sub

Private Sub Press(ByVal Keys As String)
    SendKeys Keys, True
    Settle 0.3
End Sub

Private Sub Driver_Timer()
    mStep = mStep + 1
    If Command$ = "slow" Then Driver.Interval = 2000
    Select Case mStep
    Case 1
        CheckAll
        Set Plate1.Look = New StdDataFormat
        Plate1.Look.Format = "0.0"
        Opener.Enabled = True
    Case 2
        AppActivate "Property Pages"
    Case 3
        Press "%t{HOME}{DOWN}"
        Press "%d{HOME}+{END}3"
    Case 4
        Press "%u"
        Check "nothing applied yet", Plate1.Look.Format, "0.0"
        Press "%a"
        Check "Number", Plate1.Look.Type & " " & Plate1.Look.Format, "1 #,##0.000"
    Case 5
        Press "%n{DOWN}"
        Press "%a"
        Check "negative numbers", Plate1.Look.Format, "#,##0.000;(#,##0.000)"
        Press "%t{HOME}{DOWN}{DOWN}{DOWN}"
        Press "%f{HOME}{DOWN}{DOWN}"
    Case 6
        Press "%a"
        Check "Date", Plate1.Look.Type & " " & Plate1.Look.Format, "1 yyyy-MM-dd"
        Press "%t{END}{UP}{UP}{UP}"
        Press "%r{HOME}+{END}On"
        Press "%l{HOME}+{END}Off"
    Case 7
        Press "%a"
        Check "Boolean", Plate1.Look.Type & " " & Plate1.Look.TrueValue & " " & TypeName(Plate1.Look.FalseValue) & " " & Plate1.Look.NullValue, "5 On Boolean Off"
        Press "%t{END}"
        Press "%c{HOME}+{END}0.00 ""m"""
    Case 8
        Press "{ENTER}"
    Case 9
        Check "Custom, and OK", Plate1.Look.Type & " " & Plate1.Look.Format & " " & mClosed, "1 0.00 ""m"" True"
        Opener.Enabled = True
    Case 10
        AppActivate "Property Pages"
        Settle 1
        Press "{ESC}"
    Case 11
        Check "Cancel", Plate1.Look.Format & " " & mClosed, "0.00 ""m"" True"
        Finish
    Case 12
        If Command$ <> "stay" Then Unload Me
    End Select
End Sub
