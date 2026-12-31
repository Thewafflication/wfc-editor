Attribute VB_Name = "EditorToolIcons"
Option Explicit

' The pictures of the toolbox. A control of a library that Windows knows has
' its own (ToolboxBitmap32 in the registry names a bitmap in its file); the
' others get a character of Windows' icon font, or a drawing.

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal dc As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal dc As Long) As Long
Private Declare Function SelectObject Lib "gdi32" ( _
    ByVal dc As Long, ByVal thing As Long) As Long
Private Declare Function GetPixel Lib "gdi32" ( _
    ByVal dc As Long, ByVal x As Long, ByVal y As Long) As Long
Private Declare Function TransparentBlt Lib "msimg32" (ByVal target As Long, _
    ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long, _
    ByVal source As Long, ByVal fromX As Long, ByVal fromY As Long, _
    ByVal fromWidth As Long, ByVal fromHeight As Long, ByVal key As Long) As Long

Private bitmaps As Collection   ' by class; Nothing for one without

' Where the bitmap of each class is, before its button is drawn first.
Private places As Collection

' The library file and class ID of a control of the toolbox.
Public Sub KnowToolIcon(ByVal kind As String, ByVal source As String)
    If places Is Nothing Then Set places = New Collection
    If bitmaps Is Nothing Then Set bitmaps = New Collection
    On Error Resume Next
    places.Add source, LCase$(kind)
End Sub

Private Function ToolBitmap(ByVal kind As String) As Object
    Dim source As String, place As String, at As Long, found As Object
    If places Is Nothing Then Exit Function
    On Error Resume Next
    source = places(LCase$(kind))
    If Len(source) = 0 Then Exit Function
    Set found = bitmaps(LCase$(kind))
    If Err.Number <> 0 Then
        Err.Clear
        place = ToolboxBitmapOf(ReadControlClassId(source, kind))
        at = InStrRev(place, ",")
        If at > 1 Then
            Set found = FileBitmap(Trim$(Left$(place, at - 1)), Val(Mid$(place, at + 1)))
        End If
        bitmaps.Add found, LCase$(kind)
    End If
    Set ToolBitmap = found
End Function

' A bitmap resource of a program file, by its number. (LoadLibrary's handle
' does not fit a Long of a 64-bit program: the file is read by its bytes.)
Private Function FileBitmap(ByVal path As String, ByVal id As Long) As Object
    Dim size As Long, head As Long, sections As Long, i As Long, at As Long
    Dim address As Long, place As Long, base As Long, entry As Long, data As String
    Dim temporary As String, colors As Long, f As Integer, bits As Long
    On Error GoTo CleanUp
    path = Unquote(path)
    If Not FileExists(path) Then Exit Function
    size = ReadFileBytes(path)
    If size < 512 Then Exit Function
    head = DWordAt(60)
    If head < 0 Or head > size - 264 Then Exit Function
    If DWordAt(head) <> &H4550 Then Exit Function
    at = head + 24 + IIf(WordAt(head + 24) = &H20B, 112, 96) + 16
    address = DWordAt(at)
    sections = head + 24 + WordAt(head + 20)
    For i = 0 To WordAt(head + 6) - 1
        at = sections + 40 * i
        If address >= DWordAt(at + 12) And address < DWordAt(at + 12) + DWordAt(at + 16) Then
            place = DWordAt(at + 12) - DWordAt(at + 20)
            base = address - place
        End If
    Next i
    If base = 0 Then Exit Function
    ' Type 2 (bitmaps), the number, then the first language.
    entry = DirectoryEntry(base, base, 2)
    If entry < 0 Then entry = DirectoryEntry(base, base + (entry And &H7FFFFFFF), id)
    If entry < 0 Then entry = DirectoryEntry(base, base + (entry And &H7FFFFFFF), -1)
    If entry <= 0 Then Exit Function
    at = DWordAt(base + entry) - place
    size = DWordAt(base + entry + 4)
    If size < 40 Or size > 65536 Then Exit Function
    bits = WordAt(at + 14)
    colors = DWordAt(at + 32)
    If colors = 0 And bits <= 8 Then colors = 2 ^ bits
    data = "BM" & DWordBytes(size + 14) & DWordBytes(0) & _
        DWordBytes(14 + DWordAt(at) + 4 * colors) & BytesText(at, size)
    temporary = EditorTempPath(Environ$("TEMP"))
    f = FreeFile
    Open temporary For Binary Access Write As #f
    Put #f, 1, data
    Close #f
    f = 0
    Set FileBitmap = LoadPicture(temporary)
CleanUp:
    On Error Resume Next
    If f <> 0 Then Close #f
    If Len(temporary) > 0 Then Kill temporary
End Function

' What a resource directory says of a number (-1: of the first one); 0 for
' nothing, below zero for another directory.
Private Function DirectoryEntry(ByVal base As Long, ByVal at As Long, _
                                ByVal id As Long) As Long
    Dim i As Long, count As Long
    count = WordAt(at + 12) + WordAt(at + 14)
    For i = 0 To count - 1
        If id = -1 Or DWordAt(at + 16 + 8 * i) = id Then
            DirectoryEntry = DWordAt(at + 20 + 8 * i)
            Exit Function
        End If
    Next i
End Function

Private Function PaintBitmap(ByVal dc As Long, ByVal image As Object, ByVal x As Long, _
                             ByVal y As Long, ByVal size As Long) As Boolean
    Dim memory As Long, before As Long, width As Long, height As Long
    memory = CreateCompatibleDC(dc)
    If memory = 0 Then Exit Function
    before = SelectObject(memory, image.Handle)
    width = CLng(image.Width * 96 / 2540)
    height = CLng(image.Height * 96 / 2540)
    ' (They are 16 by 15; the corner has the color that is not seen.)
    PaintBitmap = TransparentBlt(dc, x, y, size, CLng(size * height / width), memory, 0, 0, _
                                 width, height, GetPixel(memory, 0, height - 1)) <> 0
    Call SelectObject(memory, before)
    Call DeleteDC(memory)
End Function

Public Sub DrawToolIcon(ByVal surface As Object, ByVal kind As String, ByVal x As Long, _
                        ByVal y As Long, ByVal size As Long, ByVal enabled As Boolean)
    Dim image As Object, glyph As Long, color As Long, u As Long, i As Long
    Set image = ToolBitmap(kind)
    If Not image Is Nothing Then
        If PaintBitmap(surface.hDC, image, x, y, size) Then Exit Sub
    End If
    u = size \ 16
    If u < 1 Then u = 1
    color = IIf(enabled, &H704020, &HA0A0A0)
    Select Case LCase$(kind)
    Case "": glyph = &HE8B0: color = 0
    Case "+": glyph = &HE710: color = IIf(enabled, &H308020, &HA0A0A0)
    Case "label": glyph = &HE8D2
    Case "textbox": glyph = &HE8AC
    Case "checkbox": glyph = &HE73A
    Case "optionbutton": glyph = &HECCB
    Case "picturebox": glyph = &HEB9F
    Case "image": glyph = &HE8B9
    Case "listbox", "mscomctllib.listview": glyph = &HE8FD
    Case "drivelistbox": glyph = &HEDA2
    Case "dirlistbox": glyph = &HE8B7
    Case "filelistbox": glyph = &HE8A5
    Case "timer": glyph = &HE916
    Case "mscomctllib.imagelist": glyph = &HE8B9
    Case "mscomctllib.slider": glyph = &HE9E9
    Case "mscomctllib.statusbar": glyph = &HE75B
    Case "mscomctllib.tabstrip": glyph = &HE8B7
    Case "mscomctllib.toolbar": glyph = &HE90E
    Case "mscomctllib.treeview": glyph = &HF003
    Case "mscomctl2.dtpicker": glyph = &HE787
    Case "mscomctl2.monthview": glyph = &HE80A
    Case "mscomctl2.updown": glyph = &HE8AB
    Case "mscomctl2.animation": glyph = &HE768
    Case "mscomdlg.commondialog": glyph = &HE8BF
    Case "mswinsocklib.winsock": glyph = &HE968
    Case "gaugelib.gauge": glyph = &HEC4A
    Case "commandbutton"
        surface.Line (x + u, y + 4 * u)-(x + 14 * u, y + 11 * u), &HE8E8E8, BF
        surface.Line (x + u, y + 4 * u)-(x + 14 * u, y + 11 * u), color, B
        surface.Line (x + 5 * u, y + 7 * u)-(x + 10 * u, y + 8 * u), color, BF
    Case "frame"
        surface.Line (x + u, y + 3 * u)-(x + 14 * u, y + 13 * u), color, B
        surface.Line (x + 3 * u, y + 2 * u)-(x + 9 * u, y + 4 * u), surface.BackColor, BF
        surface.Line (x + 4 * u, y + 3 * u)-(x + 8 * u, y + 3 * u), color
        surface.Line (x + 4 * u, y + 2 * u)-(x + 8 * u, y + 2 * u), color
    Case "combobox", "mscomctllib.imagecombo"
        surface.Line (x + u, y + 4 * u)-(x + 14 * u, y + 11 * u), vbWhite, BF
        surface.Line (x + u, y + 4 * u)-(x + 14 * u, y + 11 * u), color, B
        surface.Line (x + 9 * u, y + 4 * u)-(x + 9 * u, y + 11 * u), color
        Arrow surface, x + 11 * u + u \ 2, y + 7 * u, 2 * u, "down", color
    Case "hscrollbar", "mscomctl2.flatscrollbar"
        surface.Line (x, y + 5 * u)-(x + 15 * u, y + 10 * u), color, B
        Arrow surface, x + 2 * u, y + 7 * u + u \ 2, 2 * u, "left", color
        Arrow surface, x + 13 * u, y + 7 * u + u \ 2, 2 * u, "right", color
        surface.Line (x + 6 * u, y + 7 * u)-(x + 9 * u, y + 8 * u), color, BF
    Case "vscrollbar"
        surface.Line (x + 5 * u, y)-(x + 10 * u, y + 15 * u), color, B
        Arrow surface, x + 7 * u + u \ 2, y + 2 * u, 2 * u, "up", color
        Arrow surface, x + 7 * u + u \ 2, y + 13 * u, 2 * u, "down", color
        surface.Line (x + 7 * u, y + 6 * u)-(x + 8 * u, y + 9 * u), color, BF
    Case "shape"
        surface.Line (x + u, y + u)-(x + 9 * u, y + 9 * u), color, B
        surface.FillStyle = 0
        surface.FillColor = surface.BackColor
        surface.Circle (x + 10 * u, y + 10 * u), 4 * u, color
        surface.FillStyle = 1
    Case "line"
        For i = 0 To u
            surface.Line (x + 2 * u + i, y + 13 * u)-(x + 13 * u + i, y + 2 * u), color
        Next i
    Case "mscomctllib.progressbar"
        surface.Line (x, y + 5 * u)-(x + 15 * u, y + 10 * u), color, B
        surface.Line (x + 2 * u, y + 7 * u)-(x + 9 * u, y + 8 * u), &H30A030, BF
    Case Else: glyph = &HEA86
    End Select
    If glyph = 0 Then Exit Sub
    If DrawGlyph(surface.hDC, glyph, x, y, size, color) Then Exit Sub
    ' Without the font: a box with the first letter.
    surface.Line (x + u, y + u)-(x + 14 * u, y + 14 * u), color, B
End Sub

Private Sub Arrow(ByVal surface As Object, ByVal x As Long, ByVal y As Long, _
                  ByVal reach As Long, ByVal way As String, ByVal color As Long)
    Dim i As Long, wide As Long
    For i = 0 To reach
        wide = IIf(way = "up" Or way = "left", i, reach - i)
        If way = "up" Or way = "down" Then
            surface.Line (x - wide, y - reach \ 2 + i)-(x + wide + 1, y - reach \ 2 + i), color
        Else
            surface.Line (x - reach \ 2 + i, y - wide)-(x - reach \ 2 + i, y + wide + 1), color
        End If
    Next i
End Sub
