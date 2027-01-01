Attribute VB_Name = "Inputs"
' What an input method gives (Chinese, Japanese, dead keys): characters without a key for each, and keys that are the method's own while it puts one together. The program
' takes the part of the method: it tells GTK's input context of the text the same things. Inputs writes inputs.txt (expected-inputs.txt); "real" (Linux, with
' GTK_IM_MODULE=gtk-im-context-simple) types Ctrl+Shift+U 4e2d as the user does; "show" stays open.
Option Explicit
#If Win32 Then
Private Declare Function gtk_window_get_toplevels Lib "gtk-4-1.dll" () As LongPtr
Private Declare Function gtk_window_get_focus Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongPtr
Private Declare Function gtk_widget_observe_controllers Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongPtr
Private Declare Function gtk_event_controller_key_get_type Lib "gtk-4-1.dll" () As LongPtr
Private Declare Function gtk_event_controller_key_get_im_context Lib "gtk-4-1.dll" (ByVal c As LongPtr) As LongPtr
Private Declare Function g_list_model_get_item Lib "gio-2.0-0.dll" (ByVal l As LongPtr, ByVal i As Long) As LongPtr
Private Declare Function g_type_check_instance_is_a Lib "gobject-2.0-0.dll" (ByVal o As LongPtr, ByVal t As LongPtr) As Long
Private Declare Sub g_signal_emit_by_name Lib "gobject-2.0-0.dll" (ByVal o As LongPtr, ByVal n As LongPtr, ByVal a As LongPtr)
#Else
Private Declare Function gtk_window_get_toplevels Lib "libgtk-4.so.1" () As LongPtr
Private Declare Function gtk_window_get_focus Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongPtr
Private Declare Function gtk_widget_observe_controllers Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongPtr
Private Declare Function gtk_event_controller_key_get_type Lib "libgtk-4.so.1" () As LongPtr
Private Declare Function gtk_event_controller_key_get_im_context Lib "libgtk-4.so.1" (ByVal c As LongPtr) As LongPtr
Private Declare Function g_list_model_get_item Lib "libgio-2.0.so.0" (ByVal l As LongPtr, ByVal i As Long) As LongPtr
Private Declare Function g_type_check_instance_is_a Lib "libgobject-2.0.so.0" (ByVal o As LongPtr, ByVal t As LongPtr) As Long
Private Declare Sub g_signal_emit_by_name Lib "libgobject-2.0.so.0" (ByVal o As LongPtr, ByVal n As LongPtr, ByVal a As LongPtr)
#End If
Public Sees As Boolean

Private Sub Turn(ByVal S As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + S: DoEvents: Loop
End Sub

Public Sub Say(ByVal S As String)
    Open "inputs.txt" For Append As #1
    Print #1, S
    Close #1
End Sub

Public Function Codes(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        Codes = Codes & IIf(i > 1, " ", "") & AscW(Mid$(Text, i, 1))
    Next
End Function

' The input context of the text that has the focus.
Private Function Context() As LongPtr
    Dim l As LongPtr, c As LongPtr, w As LongPtr, i As Long
    w = g_list_model_get_item(gtk_window_get_toplevels(), 0)
    l = gtk_widget_observe_controllers(gtk_window_get_focus(w))
    Do
        c = g_list_model_get_item(l, i)
        If c = 0 Then Exit Function
        If g_type_check_instance_is_a(c, gtk_event_controller_key_get_type()) <> 0 Then Context = gtk_event_controller_key_get_im_context(c)
        i = i + 1
    Loop While Context = 0
End Function

' Text in UTF-8, as bytes in hexadecimal.
Private Sub Gives(ByVal Hexes As String)
    Dim b(0 To 31) As Byte, i As Long
    For i = 1 To Len(Hexes) Step 2: b(i \ 2) = Val("&H" & Mid$(Hexes, i, 2)): Next
    g_signal_emit_by_name Context(), StrPtr(StrConv("commit" & vbNullChar, vbFromUnicode)), VarPtr(b(0))
End Sub

Private Sub Begins(ByVal Yes As Boolean)
    g_signal_emit_by_name Context(), StrPtr(StrConv(IIf(Yes, "preedit-start", "preedit-end") & vbNullChar, vbFromUnicode)), 0
End Sub

Private Sub Each(ByVal c As Object)
    Say "-- " & c.Name
    c.SetFocus: Turn 0.3
    Gives "E4B8ADE69687"                                    ' two Chinese characters
    Gives "F09F9880"                                        ' one that is two units of a String
    Gives "617862"                                          ' axb: the program takes the x out
    c.SelStart = 1: c.SelLength = 3
    Gives "71"                                              ' q in place of three: the program makes another character of it
    c.SelStart = 0: c.SelLength = 2
    Clipboard.Clear: Clipboard.SetText "pp": Turn 0.3
    SendKeys "^v", True: Turn 0.5
    Say "then " & Codes(c.Text) & ", at " & c.SelStart
End Sub

Sub Main()
    If Command$ = "show" Then GInput.Show: Exit Sub
    If Dir$("inputs.txt") <> "" Then Kill "inputs.txt"
    GInput.Show
    AppActivate "Input methods and GTK"
    Turn 1
    If Command$ = "real" Then
        SendKeys "^+u", True: Turn 0.3: SendKeys "4e2d", True: Turn 0.5: SendKeys "{ENTER}", True: Turn 0.5
        SendKeys "a", True: Turn 0.5
        Unload GInput
        Exit Sub
    End If
    Each GInput.Text1
    Each GInput.Text2
    Each GInput.Combo1
    Say "-- the form sees them first"
    Sees = True
    GInput.Text1.Text = ""
    GInput.Text1.SetFocus: Turn 0.3
    Gives "E4B8AD"
    Sees = False
    Say "-- Enter belongs to the input method"
    Begins True
    SendKeys "{ENTER}", True: Turn 0.5
    Begins False
    SendKeys "{ENTER}", True: Turn 0.5
    Say "-- a locked one has no input method, but its keys come"
    GInput.Text1.Locked = True: Turn 0.2
    Say CStr(Context() = 0)
    SendKeys "a", True: Turn 0.3
    GInput.Text1.Locked = False: Turn 0.2
    SendKeys "b", True: Turn 0.3
    Unload GInput
End Sub
