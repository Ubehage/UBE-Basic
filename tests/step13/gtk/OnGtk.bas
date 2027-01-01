Attribute VB_Name = "OnGtk"
' What the tests ask GTK themselves. GTK has a thread of its own, and nobody else may call it: GLib runs Serves there, and who asks waits for the answer.
Option Explicit
#If Win32 Then
Private Declare Function g_idle_add_full Lib "glib-2.0-0.dll" (ByVal p As Long, ByVal f As LongPtr, ByVal d As LongPtr, ByVal n As LongPtr) As Long
Private Declare Function gtk_settings_get_default Lib "gtk-4-1.dll" () As LongPtr
Private Declare Sub g_object_set_property Lib "gobject-2.0-0.dll" (ByVal o As LongPtr, ByVal n As String, ByVal v As LongPtr)
Private Declare Sub g_object_get_property Lib "gobject-2.0-0.dll" (ByVal o As LongPtr, ByVal n As String, ByVal v As LongPtr)
Private Declare Function gtk_window_get_toplevels Lib "gtk-4-1.dll" () As LongPtr
Private Declare Function g_list_model_get_item Lib "gio-2.0-0.dll" (ByVal m As LongPtr, ByVal i As Long) As LongPtr
Private Declare Function gtk_widget_get_width Lib "gtk-4-1.dll" (ByVal w As LongPtr) As Long
Private Declare Function gtk_widget_get_height Lib "gtk-4-1.dll" (ByVal w As LongPtr) As Long
Private Declare Sub gtk_window_set_default_size Lib "gtk-4-1.dll" (ByVal w As LongPtr, ByVal x As Long, ByVal y As Long)
Private Declare Function gtk_widget_get_frame_clock Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongPtr
Private Declare Function gdk_frame_clock_get_frame_counter Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongLong
Private Declare Function gtk_window_get_focus Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongPtr
Private Declare Function gtk_widget_observe_controllers Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongPtr
Private Declare Function gtk_event_controller_key_get_type Lib "gtk-4-1.dll" () As LongPtr
Private Declare Function gtk_event_controller_key_get_im_context Lib "gtk-4-1.dll" (ByVal c As LongPtr) As LongPtr
Private Declare Function g_type_check_instance_is_a Lib "gobject-2.0-0.dll" (ByVal o As LongPtr, ByVal t As LongPtr) As Long
Private Declare Sub g_signal_emit_by_name Lib "gobject-2.0-0.dll" (ByVal o As LongPtr, ByVal n As String, ByVal a As LongPtr)
#Else
Private Declare Function g_idle_add_full Lib "libglib-2.0.so.0" (ByVal p As Long, ByVal f As LongPtr, ByVal d As LongPtr, ByVal n As LongPtr) As Long
Private Declare Function gtk_settings_get_default Lib "libgtk-4.so.1" () As LongPtr
Private Declare Sub g_object_set_property Lib "libgobject-2.0.so.0" (ByVal o As LongPtr, ByVal n As String, ByVal v As LongPtr)
Private Declare Sub g_object_get_property Lib "libgobject-2.0.so.0" (ByVal o As LongPtr, ByVal n As String, ByVal v As LongPtr)
Private Declare Function gtk_window_get_toplevels Lib "libgtk-4.so.1" () As LongPtr
Private Declare Function g_list_model_get_item Lib "libgio-2.0.so.0" (ByVal m As LongPtr, ByVal i As Long) As LongPtr
Private Declare Function gtk_widget_get_width Lib "libgtk-4.so.1" (ByVal w As LongPtr) As Long
Private Declare Function gtk_widget_get_height Lib "libgtk-4.so.1" (ByVal w As LongPtr) As Long
Private Declare Sub gtk_window_set_default_size Lib "libgtk-4.so.1" (ByVal w As LongPtr, ByVal x As Long, ByVal y As Long)
Private Declare Function gtk_widget_get_frame_clock Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongPtr
Private Declare Function gdk_frame_clock_get_frame_counter Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongLong
Private Declare Function gtk_window_get_focus Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongPtr
Private Declare Function gtk_widget_observe_controllers Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongPtr
Private Declare Function gtk_event_controller_key_get_type Lib "libgtk-4.so.1" () As LongPtr
Private Declare Function gtk_event_controller_key_get_im_context Lib "libgtk-4.so.1" (ByVal c As LongPtr) As LongPtr
Private Declare Function g_type_check_instance_is_a Lib "libgobject-2.0.so.0" (ByVal o As LongPtr, ByVal t As LongPtr) As Long
Private Declare Sub g_signal_emit_by_name Lib "libgobject-2.0.so.0" (ByVal o As LongPtr, ByVal n As String, ByVal a As LongPtr)
#End If
Private mOne As New Mutex
Private mWhat As String, mName As String, mA As LongPtr, mB As LongPtr, mGot As LongLong, mDone As Long

' One question. What: frames, width, height, grow (A, B), set (Name, kind A, value B), get (Name), context (the input context of what has the focus), signal (Name, argument A: to that).
Public Function AskGtk(ByVal What As String, Optional ByVal Name As String, Optional ByVal A As LongPtr, Optional ByVal B As LongPtr) As LongLong
    Dim n As Long
    mOne.Enter
    mWhat = What: mName = Name: mA = A: mB = B: mGot = 0
    AtomicExchange mDone, 0
    n = g_idle_add_full(-200, AddressOf Serves, 0, 0)
    Do While AtomicAdd(mDone, 0) = 0: Loop
    AskGtk = mGot
    mOne.Leave
End Function

Public Function Frames() As LongLong
    Frames = AskGtk("frames")
End Function

Private Function Serves(ByVal Data As LongPtr) As Long
    Dim w As LongPtr, v(0 To 2) As LongLong
    w = g_list_model_get_item(gtk_window_get_toplevels(), 0)
    Select Case mWhat
    Case "frames": mGot = gdk_frame_clock_get_frame_counter(gtk_widget_get_frame_clock(w))
    Case "width": mGot = gtk_widget_get_width(w)
    Case "height": mGot = gtk_widget_get_height(w)
    Case "grow": gtk_window_set_default_size w, gtk_widget_get_width(w) + CLng(mA), gtk_widget_get_height(w) + CLng(mB)
    Case "set": v(0) = mA: v(1) = mB: g_object_set_property gtk_settings_get_default(), mName, VarPtr(v(0))
    Case "get": v(0) = 24: g_object_get_property gtk_settings_get_default(), mName, VarPtr(v(0)): mGot = v(1) And &H7FFFFFFF^
    Case "context": mGot = Context(w)
    Case "signal": g_signal_emit_by_name Context(w), mName, mA
    End Select
    AtomicExchange mDone, 1
End Function

' The input context of the text that has the focus.
Private Function Context(ByVal w As LongPtr) As LongPtr
    Dim l As LongPtr, c As LongPtr, i As Long
    l = gtk_widget_observe_controllers(gtk_window_get_focus(w))
    Do
        c = g_list_model_get_item(l, i)
        If c = 0 Then Exit Function
        If g_type_check_instance_is_a(c, gtk_event_controller_key_get_type()) <> 0 Then Context = gtk_event_controller_key_get_im_context(c)
        i = i + 1
    Loop While Context = 0
End Function
