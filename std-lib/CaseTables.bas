Attribute VB_Name = "CaseTables"
' The upper and the lower case of every unit (Strings.UCase, LCase; Searches.bas).
Option Explicit

Private UpperTable As LongLong     ' 65536 units: the upper case of each, made at first use
Private LowerTable As LongLong     ' the same for lower case

' The upper or lower table, made by the first thread that needs it (a thread that loses the race frees
' its own copy and takes the winner's).
Public Function CaseTable(ByVal Upper As Boolean) As LongLong
    Dim t As LongLong, k As Long, old As LongLong
    If Upper Then t = AtomicAdd(UpperTable, 0) Else t = AtomicAdd(LowerTable, 0)
    If t <> 0 Then CaseTable = t: Exit Function
    t = MemAlloc(131072)
    For k = 0 To 65535
        PutUnit t + k * 2, k
    Next
    If Upper Then
        UpperRuns t
        old = AtomicCompareExchange(UpperTable, t, 0)
    Else
        LowerRuns t
        old = AtomicCompareExchange(LowerTable, t, 0)
    End If
    If old <> 0 Then
        MemFree t
        t = old
    End If
    CaseTable = t
End Function

' A copy of Text in upper or lower case, by the shared tables (the same as Windows, on every system):
' one unit for one unit, so the length never changes; of the surrogate pairs, Windows maps Deseret.
Public Function MapCase(Text As String, ByVal Upper As Boolean) As String
    Dim s As LongLong, n As LongLong, r As LongLong, t As LongLong, k As LongLong, u As Long, lo As Long, cp As Long
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    t = CaseTable(Upper)
    r = StrAlloc(n * 2)
    k = 0
    Do While k < n
        u = UnitAt(s, k)
        If u = &HD801& And k + 1 < n Then lo = UnitAt(s, k + 1) Else lo = 0
        If lo >= &HDC00& And lo <= &HDFFF& Then
            cp = &H10400 + (lo - &HDC00&)
            If Upper And cp >= &H10428 And cp <= &H1044F Then lo = lo - 40
            If Not Upper And cp >= &H10400 And cp <= &H10427 Then lo = lo + 40
            PutUnit r + k * 2, u
            PutUnit r + k * 2 + 2, lo
            k = k + 2
        Else
            MemInteger(r + k * 2) = MemInteger(t + u * 2)
            k = k + 1
        End If
    Loop
    MapCase = StrTake(r)
End Function

Private Function UnitAt(ByVal S As LongLong, ByVal K As LongLong) As Long
    UnitAt = MemInteger(S + K * 2) And &HFFFF&
End Function

' Stores a unit (0 to 65535) at an address.
Private Sub PutUnit(ByVal Address As LongLong, ByVal Unit As Long)
    If Unit > 32767 Then MemInteger(Address) = Unit - 65536 Else MemInteger(Address) = Unit
End Sub

' Count units from First, Stp apart, map to themselves + Delta.
Private Sub R(ByVal T As LongLong, ByVal First As Long, ByVal Count As Long, ByVal Stp As Long, ByVal Delta As Long)
    Dim i As Long, u As Long
    For i = 0 To Count - 1
        u = First + i * Stp
        PutUnit T + u * 2, u + Delta
    Next
End Sub

' The tables, as runs of units with the same distance to their mapping. Taken from Windows 10.0.26300
' (CharUpperBuffW / CharLowerBuffW for every unit; LCMapStringEx without LINGUISTIC_CASING agreed on
' every unit), 2026-12-26.
Private Sub UpperRuns(ByVal T As LongLong)
    R T, &H61&, 26, 1, -32
    R T, &HE0&, 23, 1, -32
    R T, &HF8&, 7, 1, -32
    R T, &HFF&, 1, 1, 121
    R T, &H101&, 24, 2, -1
    R T, &H133&, 3, 2, -1
    R T, &H13A&, 8, 2, -1
    R T, &H14B&, 23, 2, -1
    R T, &H17A&, 3, 2, -1
    R T, &H180&, 1, 1, 195
    R T, &H183&, 2, 2, -1
    R T, &H188&, 1, 1, -1
    R T, &H18C&, 1, 1, -1
    R T, &H192&, 1, 1, -1
    R T, &H195&, 1, 1, 97
    R T, &H199&, 1, 1, -1
    R T, &H19A&, 1, 1, 163
    R T, &H19E&, 1, 1, 130
    R T, &H1A1&, 3, 2, -1
    R T, &H1A8&, 1, 1, -1
    R T, &H1AD&, 1, 1, -1
    R T, &H1B0&, 1, 1, -1
    R T, &H1B4&, 2, 2, -1
    R T, &H1B9&, 1, 1, -1
    R T, &H1BD&, 1, 1, -1
    R T, &H1BF&, 1, 1, 56
    R T, &H1C6&, 1, 1, -2
    R T, &H1C9&, 1, 1, -2
    R T, &H1CC&, 1, 1, -2
    R T, &H1CE&, 8, 2, -1
    R T, &H1DD&, 1, 1, -79
    R T, &H1DF&, 9, 2, -1
    R T, &H1F3&, 1, 1, -2
    R T, &H1F5&, 1, 1, -1
    R T, &H1F9&, 20, 2, -1
    R T, &H223&, 9, 2, -1
    R T, &H23C&, 1, 1, -1
    R T, &H242&, 1, 1, -1
    R T, &H247&, 5, 2, -1
    R T, &H250&, 1, 1, 10783
    R T, &H251&, 1, 1, 10780
    R T, &H253&, 1, 1, -210
    R T, &H254&, 1, 1, -206
    R T, &H256&, 2, 1, -205
    R T, &H259&, 1, 1, -202
    R T, &H25B&, 1, 1, -203
    R T, &H260&, 1, 1, -205
    R T, &H263&, 1, 1, -207
    R T, &H268&, 1, 1, -209
    R T, &H269&, 1, 1, -211
    R T, &H26B&, 1, 1, 10743
    R T, &H26F&, 1, 1, -211
    R T, &H271&, 1, 1, 10749
    R T, &H272&, 1, 1, -213
    R T, &H275&, 1, 1, -214
    R T, &H27D&, 1, 1, 10727
    R T, &H280&, 1, 1, -218
    R T, &H283&, 1, 1, -218
    R T, &H288&, 1, 1, -218
    R T, &H289&, 1, 1, -69
    R T, &H28A&, 2, 1, -217
    R T, &H28C&, 1, 1, -71
    R T, &H292&, 1, 1, -219
    R T, &H371&, 2, 2, -1
    R T, &H377&, 1, 1, -1
    R T, &H37B&, 3, 1, 130
    R T, &H3AC&, 1, 1, -38
    R T, &H3AD&, 3, 1, -37
    R T, &H3B1&, 17, 1, -32
    R T, &H3C3&, 9, 1, -32
    R T, &H3CC&, 1, 1, -64
    R T, &H3CD&, 2, 1, -63
    R T, &H3D7&, 1, 1, -8
    R T, &H3D9&, 12, 2, -1
    R T, &H3F2&, 1, 1, 7
    R T, &H3F8&, 1, 1, -1
    R T, &H3FB&, 1, 1, -1
    R T, &H430&, 32, 1, -32
    R T, &H450&, 16, 1, -80
    R T, &H461&, 17, 2, -1
    R T, &H48B&, 27, 2, -1
    R T, &H4C2&, 7, 2, -1
    R T, &H4CF&, 1, 1, -15
    R T, &H4D1&, 42, 2, -1
    R T, &H561&, 38, 1, -48
    R T, &H1D79&, 1, 1, 35332
    R T, &H1D7D&, 1, 1, 3814
    R T, &H1E01&, 75, 2, -1
    R T, &H1EA1&, 48, 2, -1
    R T, &H1F00&, 8, 1, 8
    R T, &H1F10&, 6, 1, 8
    R T, &H1F20&, 8, 1, 8
    R T, &H1F30&, 8, 1, 8
    R T, &H1F40&, 6, 1, 8
    R T, &H1F51&, 4, 2, 8
    R T, &H1F60&, 8, 1, 8
    R T, &H1F70&, 2, 1, 74
    R T, &H1F72&, 4, 1, 86
    R T, &H1F76&, 2, 1, 100
    R T, &H1F78&, 2, 1, 128
    R T, &H1F7A&, 2, 1, 112
    R T, &H1F7C&, 2, 1, 126
    R T, &H1F80&, 8, 1, 8
    R T, &H1F90&, 8, 1, 8
    R T, &H1FA0&, 8, 1, 8
    R T, &H1FB0&, 2, 1, 8
    R T, &H1FB3&, 1, 1, 9
    R T, &H1FC3&, 1, 1, 9
    R T, &H1FD0&, 2, 1, 8
    R T, &H1FE0&, 2, 1, 8
    R T, &H1FE5&, 1, 1, 7
    R T, &H1FF3&, 1, 1, 9
    R T, &H214E&, 1, 1, -28
    R T, &H2170&, 16, 1, -16
    R T, &H2184&, 1, 1, -1
    R T, &H24D0&, 26, 1, -26
    R T, &H2C30&, 47, 1, -48
    R T, &H2C61&, 1, 1, -1
    R T, &H2C65&, 1, 1, -10795
    R T, &H2C66&, 1, 1, -10792
    R T, &H2C68&, 3, 2, -1
    R T, &H2C73&, 1, 1, -1
    R T, &H2C76&, 1, 1, -1
    R T, &H2C81&, 50, 2, -1
    R T, &H2D00&, 38, 1, -7264
    R T, &HA641&, 16, 2, -1
    R T, &HA663&, 6, 2, -1
    R T, &HA681&, 12, 2, -1
    R T, &HA723&, 7, 2, -1
    R T, &HA733&, 31, 2, -1
    R T, &HA77A&, 2, 2, -1
    R T, &HA77F&, 5, 2, -1
    R T, &HA78C&, 1, 1, -1
    R T, &HFF41&, 26, 1, -32
End Sub

Private Sub LowerRuns(ByVal T As LongLong)
    R T, &H41&, 26, 1, 32
    R T, &HC0&, 23, 1, 32
    R T, &HD8&, 7, 1, 32
    R T, &H100&, 24, 2, 1
    R T, &H132&, 3, 2, 1
    R T, &H139&, 8, 2, 1
    R T, &H14A&, 23, 2, 1
    R T, &H178&, 1, 1, -121
    R T, &H179&, 3, 2, 1
    R T, &H181&, 1, 1, 210
    R T, &H182&, 2, 2, 1
    R T, &H186&, 1, 1, 206
    R T, &H187&, 1, 1, 1
    R T, &H189&, 2, 1, 205
    R T, &H18B&, 1, 1, 1
    R T, &H18E&, 1, 1, 79
    R T, &H18F&, 1, 1, 202
    R T, &H190&, 1, 1, 203
    R T, &H191&, 1, 1, 1
    R T, &H193&, 1, 1, 205
    R T, &H194&, 1, 1, 207
    R T, &H196&, 1, 1, 211
    R T, &H197&, 1, 1, 209
    R T, &H198&, 1, 1, 1
    R T, &H19C&, 1, 1, 211
    R T, &H19D&, 1, 1, 213
    R T, &H19F&, 1, 1, 214
    R T, &H1A0&, 3, 2, 1
    R T, &H1A6&, 1, 1, 218
    R T, &H1A7&, 1, 1, 1
    R T, &H1A9&, 1, 1, 218
    R T, &H1AC&, 1, 1, 1
    R T, &H1AE&, 1, 1, 218
    R T, &H1AF&, 1, 1, 1
    R T, &H1B1&, 2, 1, 217
    R T, &H1B3&, 2, 2, 1
    R T, &H1B7&, 1, 1, 219
    R T, &H1B8&, 1, 1, 1
    R T, &H1BC&, 1, 1, 1
    R T, &H1C4&, 1, 1, 2
    R T, &H1C7&, 1, 1, 2
    R T, &H1CA&, 1, 1, 2
    R T, &H1CD&, 8, 2, 1
    R T, &H1DE&, 9, 2, 1
    R T, &H1F1&, 1, 1, 2
    R T, &H1F4&, 1, 1, 1
    R T, &H1F6&, 1, 1, -97
    R T, &H1F7&, 1, 1, -56
    R T, &H1F8&, 20, 2, 1
    R T, &H220&, 1, 1, -130
    R T, &H222&, 9, 2, 1
    R T, &H23A&, 1, 1, 10795
    R T, &H23B&, 1, 1, 1
    R T, &H23D&, 1, 1, -163
    R T, &H23E&, 1, 1, 10792
    R T, &H241&, 1, 1, 1
    R T, &H243&, 1, 1, -195
    R T, &H244&, 1, 1, 69
    R T, &H245&, 1, 1, 71
    R T, &H246&, 5, 2, 1
    R T, &H370&, 2, 2, 1
    R T, &H376&, 1, 1, 1
    R T, &H386&, 1, 1, 38
    R T, &H388&, 3, 1, 37
    R T, &H38C&, 1, 1, 64
    R T, &H38E&, 2, 1, 63
    R T, &H391&, 17, 1, 32
    R T, &H3A3&, 9, 1, 32
    R T, &H3CF&, 1, 1, 8
    R T, &H3D8&, 12, 2, 1
    R T, &H3F7&, 1, 1, 1
    R T, &H3F9&, 1, 1, -7
    R T, &H3FA&, 1, 1, 1
    R T, &H3FD&, 3, 1, -130
    R T, &H400&, 16, 1, 80
    R T, &H410&, 32, 1, 32
    R T, &H460&, 17, 2, 1
    R T, &H48A&, 27, 2, 1
    R T, &H4C0&, 1, 1, 15
    R T, &H4C1&, 7, 2, 1
    R T, &H4D0&, 42, 2, 1
    R T, &H531&, 38, 1, 48
    R T, &H10A0&, 38, 1, 7264
    R T, &H1E00&, 75, 2, 1
    R T, &H1EA0&, 48, 2, 1
    R T, &H1F08&, 8, 1, -8
    R T, &H1F18&, 6, 1, -8
    R T, &H1F28&, 8, 1, -8
    R T, &H1F38&, 8, 1, -8
    R T, &H1F48&, 6, 1, -8
    R T, &H1F59&, 4, 2, -8
    R T, &H1F68&, 8, 1, -8
    R T, &H1F88&, 8, 1, -8
    R T, &H1F98&, 8, 1, -8
    R T, &H1FA8&, 8, 1, -8
    R T, &H1FB8&, 2, 1, -8
    R T, &H1FBA&, 2, 1, -74
    R T, &H1FBC&, 1, 1, -9
    R T, &H1FC8&, 4, 1, -86
    R T, &H1FCC&, 1, 1, -9
    R T, &H1FD8&, 2, 1, -8
    R T, &H1FDA&, 2, 1, -100
    R T, &H1FE8&, 2, 1, -8
    R T, &H1FEA&, 2, 1, -112
    R T, &H1FEC&, 1, 1, -7
    R T, &H1FF8&, 2, 1, -128
    R T, &H1FFA&, 2, 1, -126
    R T, &H1FFC&, 1, 1, -9
    R T, &H2132&, 1, 1, 28
    R T, &H2160&, 16, 1, 16
    R T, &H2183&, 1, 1, 1
    R T, &H24B6&, 26, 1, 26
    R T, &H2C00&, 47, 1, 48
    R T, &H2C60&, 1, 1, 1
    R T, &H2C62&, 1, 1, -10743
    R T, &H2C63&, 1, 1, -3814
    R T, &H2C64&, 1, 1, -10727
    R T, &H2C67&, 3, 2, 1
    R T, &H2C6D&, 1, 1, -10780
    R T, &H2C6E&, 1, 1, -10749
    R T, &H2C6F&, 1, 1, -10783
    R T, &H2C72&, 1, 1, 1
    R T, &H2C75&, 1, 1, 1
    R T, &H2C80&, 50, 2, 1
    R T, &HA640&, 16, 2, 1
    R T, &HA662&, 6, 2, 1
    R T, &HA680&, 12, 2, 1
    R T, &HA722&, 7, 2, 1
    R T, &HA732&, 31, 2, 1
    R T, &HA779&, 2, 2, 1
    R T, &HA77D&, 1, 1, -35332
    R T, &HA77E&, 5, 2, 1
    R T, &HA78B&, 1, 1, 1
    R T, &HFF21&, 26, 1, 32
End Sub
