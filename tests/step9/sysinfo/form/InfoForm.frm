VERSION 5.00
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.Form InfoForm 
   Caption         =   "SysInfo"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   4500
   Begin SysInfoLib.SysInfo One 
      Left            =   600
      Tag             =   "first"
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo Many 
      Index           =   0
      Left            =   600
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo Many 
      Index           =   3
      Left            =   1800
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
End
Attribute VB_Name = "InfoForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Load()
    Note "Load"
End Sub
Private Sub One_TimeChanged()
    Note "One"
End Sub
Private Sub One_DeviceArrival(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
    Note "DeviceArrival " & DeviceType & " " & DeviceID & " " & DeviceName & " " & DeviceData
End Sub
Private Sub One_DeviceOtherEvent(ByVal DeviceType As Long, ByVal EventName As String, ByVal DataPointer As Long)
    Note "DeviceOtherEvent " & DeviceType & " " & EventName & " " & (DataPointer <> 0)
End Sub
Private Sub One_KeyboardLayoutChanged()
    Note "Layout"
End Sub
Private Sub Many_TimeChanged(Index As Integer)
    Note "Many" & Index
End Sub
Private Sub Many_SessionEnding(Index As Integer, ByVal Reason As Integer, Cancel As Boolean)
    Note "Ending" & Index
    If Index = 3 Then Cancel = True
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Note "Unload"
End Sub
