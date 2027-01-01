Attribute VB_Name = "GtkPlace"
' Where GTK's files are on Windows (lin-lib/GtkPlace.bas has the same procedures): for the programs that use it (gtk-lib), and for the IDE (GtkSeen.bas).
Option Explicit

Private Declare Function LoadLibraryExW Lib "kernel32" (ByVal path As LongPtr, ByVal none As LongPtr, ByVal flags As Long) As LongPtr
Private Declare Function FreeLibrary Lib "kernel32" (ByVal h As LongPtr) As Long
Private Declare Function SearchPathW Lib "kernel32" (ByVal path As LongPtr, ByVal file As LongPtr, ByVal ending As LongPtr, ByVal room As Long, ByVal buffer As LongPtr, ByVal part As LongPtr) As Long

' The files of ~Name, the one to be named in an error first: those of gvsbuild, then those of MSYS2.
Public Function GtkFiles(ByRef Name As String) As String
    Select Case Name
    Case "gtk": GtkFiles = "gtk-4-1.dll|libgtk-4-1.dll"
    Case "glib": GtkFiles = "glib-2.0-0.dll|libglib-2.0-0.dll"
    Case "gobject": GtkFiles = "gobject-2.0-0.dll|libgobject-2.0-0.dll"
    Case "gio": GtkFiles = "gio-2.0-0.dll|libgio-2.0-0.dll"
    End Select
End Function

' The file that is missing when File cannot be loaded: itself or one that it needs. Windows does not say which; so the files are asked what they need
' (the import directory of each; none of them runs). Folder: for a program that is started there; "": for this one.
Public Function MissingFile(ByRef File As String, ByRef Folder As String) As String
    Dim seen As String, places As String
    If Folder <> "" Then places = Folder & ";" & Environ$("SystemRoot") & "\System32;" & Environ$("SystemRoot") & ";" & Environ$("PATH")
    MissingFile = MissingIn(File, places, seen)
End Function

Private Function MissingIn(ByVal File As String, ByRef Places As String, ByRef Seen As String) As String
    Dim path As String, n As Long, h As LongLong, base As LongLong, p As LongLong
    If InStr(1, Seen, "|" & File & "|", vbTextCompare) > 0 Then Exit Function
    Seen = Seen & "|" & File & "|"
    If LCase$(Left$(File, 7)) = "api-ms-" Or LCase$(Left$(File, 7)) = "ext-ms-" Then Exit Function      ' (names that Windows itself resolves)
    path = String$(1024, 0)
    n = SearchPathW(IIf(Places = "", 0^, StrPtr(Places)), StrPtr(File), 0, 1024, StrPtr(path), 0)
    If n = 0 Then MissingIn = File: Exit Function
    path = Left$(path, n)
    If InStr(1, path, Environ$("SystemRoot") & "\", vbTextCompare) = 1 Then Exit Function
    h = LoadLibraryExW(StrPtr(path), 0, 32)                 ' LOAD_LIBRARY_AS_IMAGE_RESOURCE: mapped as when it runs
    If h = 0 Then Exit Function
    base = h And -4^
    p = base + MemLong(base + 60)                           ' the PE header; the directory of imports is the second one
    If MemInteger(p + 24) = 523 Then
        n = MemLong(p + 144)
        If n <> 0 Then
            p = base + n
            Do While MemLong(p + 12) <> 0 And MissingIn = ""
                MissingIn = MissingIn(NameAt(base + MemLong(p + 12)), Places, Seen)
                p = p + 20
            Loop
        End If
    End If
    FreeLibrary h
End Function

Private Function NameAt(ByVal P As LongLong) As String
    Do While MemByte(P) <> 0
        NameAt = NameAt & ChrW$(MemByte(P)): P = P + 1
    Loop
End Function
