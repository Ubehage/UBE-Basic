VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkStage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The form that the controls of GTK stand on which the IDE's designer shows (GtkSpot.cls). GTK draws only what is shown: so it is shown, where nobody sees
' it. All controls are in its corner, one over the other: each has a picture of its own.
Option Explicit
Inherits GtkForm

Private Const ANSWERS As LongLong = 1000   ' how long GTK may take for a frame, in ms, when the screen never lets it draw
Private mStale As Boolean         ' something was changed that GTK has not drawn yet
Private mFrames As Long           ' how many it has drawn
Private mWide As Long             ' the size of the largest control, in pixels
Private mHigh As Long

Friend Sub Raise()
    Dim v(0 To 2) As LongLong
    Ready
    ' (nothing moves here: a picture is that of the end, and a cursor does not blink)
    v(0) = 20                                                        ' G_TYPE_BOOLEAN, False
    g_object_set_property gtk_settings_get_default(), U("gtk-enable-animations"), VarPtr(v(0))
    g_object_set_property gtk_settings_get_default(), U("gtk-cursor-blink"), VarPtr(v(0))
    gtk_window_set_decorated Widget, 0
    gtk_window_set_default_size Widget, 200, 100
    gtk_widget_realize Widget
    GtkSys.HideStage Widget
    gtk_widget_set_visible Widget, 1
    GtkSys.HideStage Widget
    gtk_widget_unset_state_flags Widget, 64                          ' GTK_STATE_FLAG_BACKDROP: the user sees it as on the active form
    Listen gtk_widget_get_frame_clock(Widget), "after-paint", ObjPtr(Me), sgPainted
    Holds 200, 100
    mStale = True
End Sub

' (A GtkShape draws only what is inside this.)
Friend Sub AreaPixels(ByRef Wide As Long, ByRef High As Long)
    Wide = mWide: High = mHigh
End Sub

' A control has this size. The area is at least as large; then what the library draws on it is drawn again.
Friend Sub Holds(ByVal Wide As Long, ByVal High As Long)
    If Wide <= mWide And High <= mHigh Then Exit Sub
    If Wide > mWide Then mWide = Wide
    If High > mHigh Then mHigh = High
    gtk_widget_queue_allocate Area
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    If What = sgPainted Then
        mFrames = mFrames + 1
    ElseIf What = sgLooks Then
        g_object_set_data A, U("ube-old"), 1
        mStale = True
    Else
        Signal = FormSignal(What, A, B, C, X, Y)
    End If
End Function

Friend Sub Changed()
    mStale = True
End Sub

' GTK draws all that was changed: first the library does what it has put off, then GTK draws a frame; until nothing is put off any more. (What the Canvas drew is a
' texture only when its place is on the screen.) False: no frame came.
Friend Function Settled() As Boolean
    Dim ends As LongLong, was As Long, k As Long
    ends = SysMilliseconds() + ANSWERS
    Do While mStale Or GtkPutOff > 0
        mStale = False
        Do While GtkPutOff > 0 And SysMilliseconds() < ends: GtkDoAll: Loop
        was = mFrames
        gtk_widget_queue_draw Area
        Do While mFrames = was
            If SysMilliseconds() >= ends Then mStale = True: Exit Function
            GtkDoAll
            If mFrames = was Then k = 0: k = SysWaitWhile(VarPtr(k), 0, 1)
        Loop
        GtkSettle                                                    ' (GTK's pictures of the controls take it over in the turn after the frame)
        GtkDoAll
    Loop
    Settled = True
End Function

' How a control looks on a form of the color Under, from GTK's picture Look: Wide by High pixels, 32 bits each, the lowest row first.
Friend Sub LookOf(ByVal Look As LongLong, ByVal Wide As Long, ByVal High As Long, ByVal Under As Long, b() As Byte)
    Dim s As LongLong, t As LongLong, r(0 To 3) As Single, top() As Long, c As Long, x As Long, y As Long, v As Long, k As Long, at As LongLong, from As Long
    ReDim top(0 To CLngLng(Wide) * High - 1)
    s = gtk_snapshot_new()
    gdk_paintable_snapshot Look, s, gdk_paintable_get_intrinsic_width(Look) * GtkScale(), gdk_paintable_get_intrinsic_height(Look) * GtkScale()
    s = gtk_snapshot_free_to_node(s)
    If s <> 0 Then                                                   ' (0: there is nothing to be seen)
        r(2) = Wide: r(3) = High
        t = gsk_renderer_render_texture(gtk_native_get_renderer(Widget), s, VarPtr(r(0)))
        gsk_render_node_unref s
        If gdk_texture_get_width(t) = Wide And gdk_texture_get_height(t) = High Then gdk_texture_download t, VarPtr(top(0)), Wide * 4^
        g_object_unref t
    End If
    ' (a pixel is blue, green, red, each times the last one, how solid it is)
    c = (Under And 255) * 65536 Or (Under And 65280) Or ((Under \ 65536) And 255)
    ReDim b(0 To CLngLng(Wide) * High * 4 - 1)
    at = VarPtr(b(0))
    For y = High - 1 To 0 Step -1
        from = y * Wide
        For x = from To from + Wide - 1
            v = top(x)
            If v = 0 Then
                v = c
            ElseIf (v And &HFF000000) <> &HFF000000 Then
                k = 255 - (((v And &HFF000000) \ &H1000000) And 255)
                v = (v And &HFFFFFF) + ((c And 255) * k + 127) \ 255 + ((((c \ 256) And 255) * k + 127) \ 255) * 256 + ((((c \ 65536) And 255) * k + 127) \ 255) * 65536
            End If
            MemLong(at) = v Or &HFF000000
            at = at + 4
        Next
    Next
End Sub
