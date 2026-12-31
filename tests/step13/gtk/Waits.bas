Attribute VB_Name = "Waits"
' The program waits (DoEvents) in each event of the mouse and the keyboard: its form goes on being drawn meanwhile, though GDK gives some of these events while it
' makes a frame (GtkData.GtkCatch). The test moves the real mouse. Waits.exe writes waits.txt (expected-waits.txt); "show" stays open for a picture.
Option Explicit
#If Win32 Then
Private Declare Function gtk_window_get_toplevels Lib "gtk-4-1.dll" () As LongPtr
Private Declare Function g_list_model_get_item Lib "gio-2.0-0.dll" (ByVal m As LongPtr, ByVal i As Long) As LongPtr
Private Declare Function gtk_widget_get_frame_clock Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongPtr
Private Declare Function gdk_frame_clock_get_frame_counter Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongLong
Private Declare Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal f As Long, ByVal x As Long, ByVal y As Long, ByVal d As Long, ByVal e As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal k As Byte, ByVal s As Byte, ByVal f As Long, ByVal e As LongPtr)
#Else
Private Declare Function gtk_window_get_toplevels Lib "libgtk-4.so.1" () As LongPtr
Private Declare Function g_list_model_get_item Lib "libgio-2.0.so.0" (ByVal m As LongPtr, ByVal i As Long) As LongPtr
Private Declare Function gtk_widget_get_frame_clock Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongPtr
Private Declare Function gdk_frame_clock_get_frame_counter Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongLong
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal d As LongPtr) As Long
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal d As LongPtr, ByVal k As LongPtr) As Byte
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal k As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private mD As LongPtr

Private Sub SetCursorPos(ByVal x As Long, ByVal y As Long)
    If mD = 0 Then mD = XOpenDisplay(0)
    XTestFakeMotionEvent mD, -1, x, y, 0
    XFlush mD
End Sub
Private Sub mouse_event(ByVal f As Long, ByVal x As Long, ByVal y As Long, ByVal d As Long, ByVal e As LongPtr)
    XTestFakeButtonEvent mD, 1, IIf(f = 2, 1, 0), 0
    XFlush mD
End Sub
Private Sub keybd_event(ByVal k As Byte, ByVal s As Byte, ByVal f As Long, ByVal e As LongPtr)
    XTestFakeKeyEvent mD, XKeysymToKeycode(mD, 97), IIf(f = 0, 1, 0), 0
    XFlush mD
End Sub
#End If
Private mDone As String, mIn As Boolean, mN As Long
Private Function Frames() As LongLong
    Frames = gdk_frame_clock_get_frame_counter(gtk_widget_get_frame_clock(g_list_model_get_item(gtk_window_get_toplevels(), 0)))
End Function
Private Sub Turn(ByVal S As Single)
    Dim t As Double
    t = Timer
    Do While Timer < t + S
        mN = mN + 1: GWaits.Label1.Caption = CStr(mN)
        DoEvents
    Loop
End Sub
Public Sub Measure(ByVal Name As String)
    Dim a As LongLong
    If mIn Or InStr(mDone, "." & Name & ".") > 0 Then Exit Sub
    mDone = mDone & "." & Name & ".": mIn = True
    a = Frames()
    Turn 0.5
    Say Name & IIf(Frames() - a > 5, " draws", " stands still")
    mIn = False
End Sub
Private Sub Say(ByVal S As String)
    Open "waits.txt" For Append As #1
    Print #1, S
    Close #1
End Sub
Private Sub Act(ByVal X As Long, ByVal Y As Long, ByVal F As Long)
    SetCursorPos X, Y
    Turn 0.7
    If F Then mouse_event F, 0, 0, 0, 0
    Turn 0.7
End Sub
Sub Main()
    Dim x As Long, y As Long
    SetCursorPos 1100, 700              ' (away from where the form comes)
    GWaits.Show
    If Command$ = "show" Then Turn 8: Unload GWaits: Exit Sub
    AppActivate "Waits of GTK"
    Turn 1
    x = GWaits.Left / 15 + 30: y = GWaits.Top / 15 + 30
    Measure "none"
    Act x + 200, y + 150, 0
    Act x + 210, y + 150, 2
    Act x + 220, y + 155, 0
    Act x + 230, y + 155, 4
    Act x + 30, y + 55, 0
    Act x + 32, y + 56, 2
    Act x + 34, y + 57, 4
    Act x + 180, y + 60, 0
    Act x + 181, y + 60, 2
    Act x + 181, y + 60, 4
    Act x + 40, y + 131, 0
    Act x + 40, y + 131, 2
    Act x + 90, y + 131, 0
    Act x + 95, y + 131, 4
    GWaits.HScroll1.Value = 0: Act x + 40, y + 131, 0
    keybd_event 65, 30, 0, 0: keybd_event 65, 30, 2, 0
    Turn 2
    Unload GWaits
End Sub
