Attribute VB_Name = "XLib"
' What std-lib uses of X11's own library.
Option Explicit

Private mGate As LongLong         ' XTurn
Private mIsReady As Long          ' 1: what is done once for the process has been

Public Declare Function XInitThreads Lib "libX11.so.6" () As Long
Public Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XGEQueryExtension Lib "libXext.so.6" (ByVal Dpy As LongPtr, ByRef Events As Long, ByRef Errors As Long) As Long
Public Declare Function XCloseDisplay Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function setlocale Lib "libc.so.6" (ByVal Category As Long, ByVal Name As LongPtr) As LongPtr
Public Declare Function XConnectionNumber Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Public Declare Function XDefaultScreen Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Public Declare Function XDisplayWidth Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long) As Long
Public Declare Function XDisplayHeight Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long) As Long
Public Declare Function XRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long) As LongPtr
Public Declare Function XMatchVisualInfo Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long, ByVal Depth As Long, ByVal Kind As Long, ByVal Info As LongPtr) As Long
Public Declare Function XCreateColormap Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Visual As LongPtr, ByVal Alloc As Long) As LongPtr
Public Declare Function XSetErrorHandler Lib "libX11.so.6" (ByVal Handler As LongPtr) As LongPtr
Public Declare Function XCreateWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Parent As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByVal W As Long, ByVal H As Long, ByVal Border As Long, ByVal Depth As Long, ByVal Class As Long, ByVal Visual As LongPtr, _
    ByVal Mask As LongPtr, ByVal Attributes As LongPtr) As LongPtr
Public Declare Function XDestroyWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr) As Long
Public Declare Function XMapWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr) As Long
Public Declare Function XUnmapWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr) As Long
Public Declare Function XWithdrawWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Screen As Long) As Long
Public Declare Function XIconifyWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Screen As Long) As Long
Public Declare Function XRaiseWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr) As Long
Public Declare Function XLowerWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr) As Long
Public Declare Function XConfigureWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Mask As Long, ByVal Changes As LongPtr) As Long
Public Declare Function XMoveResizeWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long) As Long
Public Declare Function XReparentWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Parent As LongPtr, ByVal X As Long, ByVal Y As Long) As Long
Public Declare Function XTranslateCoordinates Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal From As LongPtr, ByVal Into As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByRef OutX As Long, ByRef OutY As Long, ByRef Child As LongPtr) As Long
Public Declare Function XQueryPointer Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByRef Root As LongPtr, ByRef Child As LongPtr, _
    ByRef RootX As Long, ByRef RootY As Long, ByRef X As Long, ByRef Y As Long, ByRef State As Long) As Long
Public Declare Function XWarpPointer Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal From As LongPtr, ByVal Into As LongPtr, ByVal SX As Long, ByVal SY As Long, _
    ByVal SW As Long, ByVal SH As Long, ByVal X As Long, ByVal Y As Long) As Long
Public Declare Function XGrabPointer Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal OwnerEvents As Long, ByVal Mask As Long, _
    ByVal PointerMode As Long, ByVal KeyMode As Long, ByVal Confine As LongPtr, ByVal Cursor As LongPtr, ByVal Time As LongPtr) As Long
Public Declare Function XUngrabPointer Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Time As LongPtr) As Long
Public Declare Function XGrabKeyboard Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal OwnerEvents As Long, _
    ByVal PointerMode As Long, ByVal KeyMode As Long, ByVal Time As LongPtr) As Long
Public Declare Function XUngrabKeyboard Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Time As LongPtr) As Long
Public Declare Function XSetInputFocus Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Revert As Long, ByVal Time As LongPtr) As Long
Public Declare Function XPending Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Public Declare Function XEventsQueued Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Mode As Long) As Long
Public Declare Function XNextEvent Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Ev As LongPtr) As Long
Public Declare Function XCheckTypedWindowEvent Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Kind As Long, ByVal Ev As LongPtr) As Long
Public Declare Function XSendEvent Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Propagate As Long, ByVal Mask As LongPtr, ByVal Ev As LongPtr) As Long
Public Declare Function XFilterEvent Lib "libX11.so.6" (ByVal Ev As LongPtr, ByVal Window As LongPtr) As Long
Public Declare Function XFlush Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Public Declare Function XWindowEvent Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Mask As LongPtr, ByVal Ev As LongPtr) As Long
Public Declare Function XSync Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Discard As Long) As Long
Public Declare Function XNextRequest Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Public Declare Function XSelectInput Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Mask As LongPtr) As Long
Public Declare Function XInternAtom Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Name As LongPtr, ByVal OnlyIfExists As Long) As LongPtr
Public Declare Function XChangeProperty Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Prop As LongPtr, ByVal Kind As LongPtr, _
    ByVal Format As Long, ByVal Mode As Long, ByVal Data As LongPtr, ByVal Count As Long) As Long
Public Declare Function XDeleteProperty Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Prop As LongPtr) As Long
Public Declare Function XGetWindowProperty Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Prop As LongPtr, ByVal Offset As LongPtr, _
    ByVal Length As LongPtr, ByVal Delete As Long, ByVal Kind As LongPtr, ByRef GotKind As LongPtr, ByRef GotFormat As Long, ByRef Count As LongPtr, _
    ByRef After As LongPtr, ByRef Data As LongPtr) As Long
Public Declare Function XFree Lib "libX11.so.6" (ByVal Data As LongPtr) As Long
Public Declare Function XSetWMProtocols Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Atoms As LongPtr, ByVal Count As Long) As Long
Public Declare Function XSetTransientForHint Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Owner As LongPtr) As Long
Public Declare Sub XSetWMNormalHints Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Hints As LongPtr)
Public Declare Function XSetWMHints Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Hints As LongPtr) As Long
Public Declare Function XSetClassHint Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Hint As LongPtr) As Long
Public Declare Function XGetDefault Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Program As LongPtr, ByVal Opt As LongPtr) As LongPtr
Public Declare Function XCreateGC Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Drawable As LongPtr, ByVal Mask As LongPtr, ByVal Values As LongPtr) As LongPtr
Public Declare Function XFreeGC Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Gc As LongPtr) As Long
Public Declare Function XCreateImage Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Visual As LongPtr, ByVal Depth As Long, ByVal Format As Long, ByVal Offset As Long, _
    ByVal Data As LongPtr, ByVal W As Long, ByVal H As Long, ByVal Pad As Long, ByVal PerLine As Long) As LongPtr
Public Declare Function XPutImage Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Drawable As LongPtr, ByVal Gc As LongPtr, ByVal Image As LongPtr, _
    ByVal SX As Long, ByVal SY As Long, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long) As Long
Public Declare Function XCreateFontCursor Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Shape As Long) As LongPtr
Public Declare Function XCreateBitmapFromData Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Drawable As LongPtr, ByVal Bits As LongPtr, ByVal W As Long, ByVal H As Long) As LongPtr
Public Declare Function XCreatePixmapCursor Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Source As LongPtr, ByVal Mask As LongPtr, ByVal Fore As LongPtr, ByVal Back As LongPtr, _
    ByVal X As Long, ByVal Y As Long) As LongPtr
Public Declare Function XFreePixmap Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Pixmap As LongPtr) As Long
Public Declare Function XFreeCursor Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Cursor As LongPtr) As Long
Public Declare Function XDefineCursor Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Cursor As LongPtr) As Long
Public Declare Function XBell Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Percent As Long) As Long
Public Declare Function XSetLocaleModifiers Lib "libX11.so.6" (ByVal Modifiers As LongPtr) As LongPtr
Public Declare Function XOpenIM Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Db As LongPtr, ByVal Name As LongPtr, ByVal Class As LongPtr) As LongPtr
Public Declare Function XCreateIC Lib "libX11.so.6" (ByVal Im As LongPtr, ParamArray More() As Variant) As LongPtr
Public Declare Sub XDestroyIC Lib "libX11.so.6" (ByVal Ic As LongPtr)
Public Declare Sub XSetICFocus Lib "libX11.so.6" (ByVal Ic As LongPtr)
Public Declare Sub XUnsetICFocus Lib "libX11.so.6" (ByVal Ic As LongPtr)
Public Declare Function Xutf8LookupString Lib "libX11.so.6" (ByVal Ic As LongPtr, ByVal Ev As LongPtr, ByVal Buffer As LongPtr, ByVal Bytes As Long, _
    ByRef Keysym As LongPtr, ByRef Status As Long) As Long
Public Declare Function XLookupString Lib "libX11.so.6" (ByVal Ev As LongPtr, ByVal Buffer As LongPtr, ByVal Bytes As Long, _
    ByRef Keysym As LongPtr, ByVal Status As LongPtr) As Long
Public Declare Function XkbKeycodeToKeysym Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Code As Byte, ByVal Group As Long, ByVal Level As Long) As LongPtr
Public Declare Function XkbSetDetectableAutoRepeat Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Detectable As Long, ByVal Supported As LongPtr) As Long
Public Declare Function XRefreshKeyboardMapping Lib "libX11.so.6" (ByVal Ev As LongPtr) As Long
Public Declare Function XQueryKeymap Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Keys As LongPtr) As Long
Public Declare Function XGetGeometry Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByRef Root As LongPtr, ByRef X As Long, ByRef Y As Long, _
    ByRef W As Long, ByRef H As Long, ByRef Border As Long, ByRef Depth As Long) As Long
Public Declare Function XGetInputFocus Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByRef Window As LongPtr, ByRef Revert As Long) As Long
Public Declare Function XSetIOErrorHandler Lib "libX11.so.6" (ByVal Handler As LongPtr) As LongPtr
Public Declare Function XSetSelectionOwner Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Selection As LongPtr, ByVal Window As LongPtr, ByVal Time As LongPtr) As Long
Public Declare Function XGetSelectionOwner Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Selection As LongPtr) As LongPtr
Public Declare Function XConvertSelection Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Selection As LongPtr, ByVal Target As LongPtr, _
    ByVal Prop As LongPtr, ByVal Window As LongPtr, ByVal Time As LongPtr) As Long

' In a program with threads: libX11 and its companions have lists of all connections, their extensions and their input methods, and do not guard them well. So one thread at a
' time opens a connection, closes one, or does that with an input method.
Public Sub XTurn(ByVal Comes As Boolean)
    If Comes Then SysLockEnter mGate Else SysLockLeave mGate
End Sub

' (Once: others may be using what setlocale frees.) Language: the text "".
Public Sub XReady(ByVal Language As LongLong)
    XTurn True
    If mIsReady = 0 Then XInitThreads: setlocale 0, Language: mIsReady = 1         ' (LC_CTYPE: the input method needs the language)
    XTurn False
End Sub

Public Sub XClosed(ByVal Dpy As LongLong)
    XTurn True
    XCloseDisplay Dpy
    XTurn False
End Sub

' (libXext throws its list of connections away when the last one in it is closed, also while another thread is about to add one: so each connection comes into that list
' here, in the turn. Without that the first use of an extension does it, and writes into memory that is freed.)
Public Function XOpened() As LongLong
    Dim a As Long, b As Long
    XTurn True
    XOpened = XOpenDisplay(0)
    If XOpened <> 0 Then a = XGEQueryExtension(XOpened, a, b)
    XTurn False
End Function
