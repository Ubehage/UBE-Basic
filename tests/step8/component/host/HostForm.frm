VERSION 5.00
Begin VB.Form HostForm 
   Caption         =   "The program"
   ClientHeight    =   2400
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   3600
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   Begin VB.CommandButton Here 
      Caption         =   "Here"
      Height          =   1800
      Left            =   300
      Top             =   300
      Width           =   3000
   End
   Begin VB.Timer Clock 
      Interval        =   100
      Left            =   0
      Top             =   0
   End
   Begin VB.Timer Stepper 
      Interval        =   300
      Left            =   0
      Top             =   600
   End
   Begin VB.Timer Clicker 
      Enabled         =   0   'False
      Left            =   0
      Top             =   1200
   End
End
Attribute VB_Name = "HostForm"
Attribute VB_PredeclaredId = True
Option Explicit

#If Linux Then
#Else
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Flags As Long) As Long
#End If

Private mParts As New Dialogs
Private mStep As Long, mTicks As Long, mClicks As Long
Private mGone As Boolean             ' (using a control of an unloaded form would load it again)
Private mAtPanel As Boolean, mThenEnter As Boolean

Private Sub Form_Load()
    #If Linux Then
    #Else
    SetWindowPos Me.hWnd, -1, 0, 0, 0, 0, 3
    #End If
End Sub

Private Sub Clock_Timer()
    mTicks = mTicks + 1
End Sub

Private Sub Here_Click()
    mClicks = mClicks + 1
End Sub

Private Sub ClickHere()
    ClickAt (Left + Width / 2) / Screen.TwipsPerPixelX, (Top + Height / 2) / Screen.TwipsPerPixelY
End Sub

Private Sub ClickPanel()
    Dim x As Long, y As Long
    mParts.PressAt x, y
    ClickAt x, y
End Sub

' Clicks while something modal is open, and then answers it with Enter if it is a message box.
Private Sub Soon(ByVal AtPanel As Boolean, ByVal ThenEnter As Boolean)
    mAtPanel = AtPanel: mThenEnter = ThenEnter
    Clicker.Interval = 700
    Clicker.Enabled = True
End Sub

Private Sub Clicker_Timer()
    If Clicker.Interval = 700 Then
        If mAtPanel Then ClickPanel Else ClickHere
        Clicker.Interval = 1300
        If Not mThenEnter Then Clicker.Enabled = False
    Else
        Clicker.Enabled = False
        PressEnter
    End If
End Sub

Private Sub Stepper_Timer()
    Dim t As Long, p As Long, s As String, n As Long
    Stepper.Enabled = False
    mStep = mStep + 1
    Stepper.Interval = 700
    Console.WriteLine "step " & mStep
    Select Case mStep
    Case 1
        mParts.ShowPanel "Stays open"
        mParts.MovePanel 850, 100
        Stepper.Interval = 1200
    Case 2
        Check "the component's timer while the program waits", mParts.Ticks >= 5, True
        ClickPanel
    Case 3
        Check "a click on the component's form", mParts.Clicks, 1
        ClickHere
    Case 4
        Check "a click on the program's form", mClicks, 1
        t = mTicks: p = mParts.Ticks
        Soon False, False
        Check "AskFor", mParts.AskFor("Modal, of the component", 2500), "typed True"
        Check "the program's form was held", mClicks, 1
        Check "the program's timer went on", mTicks - t >= 10, True
        Check "the other panel's timer went on", mParts.Ticks - p >= 10, True
    Case 5
        ClickHere
    Case 6
        Check "the program's form is free again", mClicks, 2
        p = mParts.Ticks
        Soon True, False
        Own.Show vbModal
        Check "the component's form was held", mParts.Clicks, 1
        Check "the component's timer went on", mParts.Ticks - p >= 10, True
    Case 7
        ClickPanel
    Case 8
        Check "the component's form is free again", mParts.Clicks, 2
        t = mTicks
        Soon False, True
        Check "Say", mParts.Say("Hello from the component"), vbOK
        Check "the program's form was held by the box", mClicks, 2
        Check "the program's timer went on with the box", mTicks - t >= 10, True
    Case 9
        p = mParts.Ticks
        Soon True, True
        Check "MsgBox", MsgBox("Hello from the program", vbInformation, "The program says"), vbOK
        Check "the component's form was held by the box", mParts.Clicks, 2
        Check "the component's timer went on with the box", mParts.Ticks - p >= 10, True
    Case 10
        ClickHere
    Case 11
        ClickPanel
    Case 12
        Check "both free at the end", mClicks & " " & mParts.Clicks, "3 3"
        mParts.ClosePanel
        Unload Me
        Exit Sub
    End Select
    If Not mGone Then Stepper.Enabled = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    mGone = True
    Done
End Sub
