Attribute VB_Name = "EditorResources"
Option Explicit

' Changing resource files (.res): each resource is a header with its type and
' name and its bytes, which start at a multiple of four. The others keep
' theirs. Whole files are strings here, one character for each byte.

Private Const TypeCursor As Long = 1
Private Const TypeBitmap As Long = 2
Private Const TypeIcon As Long = 3
Private Const TypeString As Long = 6
Private Const TypeIconGroup As Long = 14

Private entries() As ResourceEntry
Private count As Long
Private content As String

Private Function LoadEntries(ByVal path As String) As String
    Dim size As Long, problem As String
    count = 0
    If Not ReadFileText(path, content) Then
        LoadEntries = FileTitle(path) & " cannot be read"
        Exit Function
    End If
    size = ReadFileBytes(path)
    count = ReadResources(size, entries, problem)
    LoadEntries = problem
End Function

Private Function SaveContent(ByVal path As String, ByVal text As String) As String
    If Not WriteFileText(path, text) Then SaveContent = FileTitle(path) & " cannot be written"
End Function

Private Function Aligned(ByVal size As Long) As Long
    Aligned = (size + 3) And Not 3
End Function

' An empty resource file: the resource that marks it as 32-bit.
Public Function EmptyResourceFile() As String
    EmptyResourceFile = DWordBytes(0) & DWordBytes(32) & String$(2, Chr$(255)) & _
        WordBytes(0) & String$(2, Chr$(255)) & WordBytes(0) & String$(16, vbNullChar)
End Function

Private Function IdBytes(ByVal id As Long, ByVal name As String) As String
    Dim i As Long
    If Len(name) = 0 Then
        IdBytes = WordBytes(&HFFFF&) & WordBytes(id)
    Else
        For i = 1 To Len(name)
            IdBytes = IdBytes & WordBytes(AscW(Mid$(name, i, 1)) And &HFFFF&)
        Next i
        IdBytes = IdBytes & WordBytes(0)
    End If
End Function

Private Function ResourceBytes(entry As ResourceEntry, ByVal data As String) As String
    Dim head As String
    head = IdBytes(entry.TypeId, entry.TypeName) & IdBytes(entry.NameId, entry.NameText)
    head = head & String$(Aligned(Len(head)) - Len(head), vbNullChar)
    head = head & DWordBytes(0) & WordBytes(entry.Flags) & WordBytes(entry.Language) & _
        DWordBytes(0) & DWordBytes(0)
    ResourceBytes = DWordBytes(Len(data)) & DWordBytes(Len(head) + 8) & head & data & _
        String$(Aligned(Len(data)) - Len(data), vbNullChar)
End Function

Private Function DataOf(ByVal index As Long) As String
    DataOf = Mid$(content, entries(index).DataOffset + 1, entries(index).DataSize)
End Function

Private Function NumberIn(ByVal data As String, ByVal at As Long, ByVal size As Long) As Long
    Dim i As Long
    If size = 4 Then
        If Asc(Mid$(data, at + 4, 1)) > 127 Then NumberIn = -1: Exit Function
    End If
    For i = size To 1 Step -1
        NumberIn = NumberIn * 256 + Asc(Mid$(data, at + i, 1))
    Next i
End Function

' What the bytes of a resource are as a file: a bitmap and an icon get the
' header that files have; the strings of a table are lines `number=text`.
' Returns "" or what went wrong.
Public Function ExtractResource(ByVal path As String, ByVal index As Long, _
                                data As String) As String
    ExtractResource = LoadEntries(path)
    If index >= count Then Exit Function
    data = DataOf(index)
    Select Case entries(index).TypeId
    Case TypeBitmap: data = "BM" & DWordBytes(Len(data) + 14) & DWordBytes(0) & _
                            DWordBytes(14 + PixelsAt(data)) & data
    Case TypeIconGroup: data = IconFile(data)
    Case TypeString: data = StringLines(index)
    End Select
    ExtractResource = ""
End Function

' Where the pixels of a bitmap start after its header, masks and colors.
Private Function PixelsAt(ByVal data As String) As Long
    Dim colors As Long, bits As Long
    If Len(data) < 40 Then PixelsAt = Len(data): Exit Function
    PixelsAt = NumberIn(data, 0, 4)
    bits = NumberIn(data, 14, 2)
    colors = NumberIn(data, 32, 4)
    If colors = 0 And bits <= 8 Then colors = 2 ^ bits
    If PixelsAt = 40 And NumberIn(data, 16, 4) = 3 Then PixelsAt = 52
    PixelsAt = PixelsAt + colors * 4
End Function

' The file of an icon: the group names the images, by their numbers.
Private Function IconFile(ByVal group As String) As String
    Dim images As Long, i As Long, j As Long, id As Long, image As String
    Dim heads As String, bodies As String
    If Len(group) < 6 Then Exit Function
    images = NumberIn(group, 4, 2)
    For i = 0 To images - 1
        id = NumberIn(group, 6 + 14 * i + 12, 2)
        image = ""
        For j = 0 To count - 1
            If entries(j).TypeId = TypeIcon And entries(j).NameId = id Then image = DataOf(j)
        Next j
        heads = heads & Mid$(group, 7 + 14 * i, 8) & DWordBytes(Len(image)) & _
            DWordBytes(6 + 16 * images + Len(bodies))
        bodies = bodies & image
    Next i
    IconFile = Left$(group, 6) & heads & bodies
End Function

Private Function StringLines(ByVal index As Long) As String
    Dim ids() As Long, texts() As String, n As Long, i As Long
    n = ReadStringTable(entries(index), ids, texts)
    For i = 0 To n - 1
        StringLines = StringLines & CStr(ids(i)) & "=" & Escaped(texts(i)) & vbCrLf
    Next i
End Function

Private Function Escaped(ByVal text As String) As String
    Escaped = Replace(Replace(Replace(text, "\", "\\"), vbCr, "\r"), vbLf, "\n")
End Function

Private Function Unescaped(ByVal text As String) As String
    Unescaped = Replace(text, "\\", Chr$(1))
    Unescaped = Replace(Replace(Unescaped, "\r", vbCr), "\n", vbLf)
    Unescaped = Replace(Unescaped, Chr$(1), "\")
End Function

' The bytes of a string table from its lines; its strings have the numbers from
' `first` to `first` + 15.
Private Function StringTable(ByVal text As String, ByVal first As Long, _
                             data As String) As String
    Dim lines() As String, i As Long, j As Long, at As Long, id As Long, item As String
    Dim values(0 To 15) As String
    lines = Split(Replace(text, vbCr, ""), vbLf)
    For i = 0 To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            at = InStr(lines(i), "=")
            If at < 2 Or Not IsNumeric(Left$(lines(i), at - 1)) Then
                StringTable = "Write each string as number=text: " & lines(i)
                Exit Function
            End If
            id = Val(lines(i))
            If id < first Or id > first + 15 Then
                StringTable = "This table has the strings " & CStr(first) & " to " & _
                    CStr(first + 15) & ", not " & CStr(id)
                Exit Function
            End If
            values(id - first) = Unescaped(Mid$(lines(i), at + 1))
        End If
    Next i
    data = ""
    For i = 0 To 15
        item = ""
        For j = 1 To Len(values(i))
            item = item & WordBytes(AscW(Mid$(values(i), j, 1)) And &HFFFF&)
        Next j
        data = data & WordBytes(Len(values(i))) & item
    Next i
End Function

' A resource gets the content of a file, in the form ExtractResource gives.
Public Function ReplaceResource(ByVal path As String, ByVal index As Long, _
                                ByVal data As String) As String
    Dim problem As String, after As Long, entry As ResourceEntry
    problem = LoadEntries(path)
    If Len(problem) > 0 Then ReplaceResource = problem: Exit Function
    If index >= count Then ReplaceResource = "The file has changed.": Exit Function
    entry = entries(index)
    If entry.TypeId = TypeIconGroup Then
        ' Its images go, and those of the new icon come in its place.
        ReplaceResource = RemoveResource(path, index)
        If Len(ReplaceResource) = 0 Then ReplaceResource = AddResource(path, entry, data)
        Exit Function
    End If
    problem = PrepareData(entry, data)
    If Len(problem) > 0 Then ReplaceResource = problem: Exit Function
    after = Aligned(entry.DataOffset + entry.DataSize)
    ReplaceResource = SaveContent(path, Left$(content, entry.HeaderOffset) & _
        ResourceBytes(entry, data) & Mid$(content, after + 1))
End Function

Private Function PrepareData(entry As ResourceEntry, data As String) As String
    Dim table As String
    Select Case entry.TypeId
    Case TypeBitmap
        If Left$(data, 2) <> "BM" Or Len(data) < 54 Then
            PrepareData = "This is not a bitmap (.bmp)."
        Else
            data = Mid$(data, 15)
        End If
    Case TypeString
        PrepareData = StringTable(data, (entry.NameId - 1) * 16, table)
        data = table
    Case TypeIcon, TypeCursor
        PrepareData = "This image belongs to an icon or cursor: change that one."
    End Select
End Function

' Takes a resource out; an icon with its images.
Public Function RemoveResource(ByVal path As String, ByVal index As Long) As String
    Dim problem As String, i As Long, kept As String, group As String, gone As String
    problem = LoadEntries(path)
    If Len(problem) > 0 Then RemoveResource = problem: Exit Function
    If index >= count Then RemoveResource = "The file has changed.": Exit Function
    If entries(index).TypeId = TypeIconGroup Then
        group = DataOf(index)
        For i = 0 To NumberIn(group, 4, 2) - 1
            gone = gone & "," & CStr(NumberIn(group, 6 + 14 * i + 12, 2)) & ","
        Next i
    End If
    kept = Left$(content, 0)
    If count > 0 Then kept = Left$(content, entries(0).HeaderOffset)
    For i = 0 To count - 1
        If i <> index And Not (entries(i).TypeId = TypeIcon And _
           InStr(gone, "," & CStr(entries(i).NameId) & ",") > 0) Then
            kept = kept & Mid$(content, entries(i).HeaderOffset + 1, _
                Aligned(entries(i).DataOffset + entries(i).DataSize) - entries(i).HeaderOffset)
        End If
    Next i
    RemoveResource = SaveContent(path, kept)
End Function

' Adds the content of a file under the type and name of `entry`.
Public Function AddResource(ByVal path As String, entry As ResourceEntry, _
                            ByVal data As String) As String
    Dim problem As String, i As Long, images As Long, id As Long, group As String
    Dim image As ResourceEntry, size As Long, at As Long
    If Not FileExists(path) Then
        problem = SaveContent(path, EmptyResourceFile())
        If Len(problem) > 0 Then AddResource = problem: Exit Function
    End If
    problem = LoadEntries(path)
    If Len(problem) > 0 Then AddResource = problem: Exit Function
    For i = 0 To count - 1
        If entries(i).TypeId = entry.TypeId And entries(i).NameId = entry.NameId And _
           LCase$(entries(i).TypeName) = LCase$(entry.TypeName) And _
           LCase$(entries(i).NameText) = LCase$(entry.NameText) And _
           entries(i).Language = entry.Language Then
            AddResource = "The file has a resource of this type and name already."
            Exit Function
        End If
        If entries(i).TypeId = TypeIcon And entries(i).NameId > id Then id = entries(i).NameId
    Next i
    content = content & String$(Aligned(Len(content)) - Len(content), vbNullChar)
    If entry.TypeId = TypeIconGroup Then
        If Len(data) < 22 Or Left$(data, 4) <> WordBytes(0) & WordBytes(1) Then
            AddResource = "This is not an icon (.ico)."
            Exit Function
        End If
        images = NumberIn(data, 4, 2)
        group = Left$(data, 6)
        image.TypeId = TypeIcon
        image.Language = entry.Language
        image.Flags = &H1010
        For i = 0 To images - 1
            id = id + 1
            image.NameId = id
            size = NumberIn(data, 6 + 16 * i + 8, 4)
            at = NumberIn(data, 6 + 16 * i + 12, 4)
            If size < 0 Or at < 0 Or at + size > Len(data) Then
                AddResource = "This icon is damaged."
                Exit Function
            End If
            group = group & Mid$(data, 7 + 16 * i, 8) & DWordBytes(size) & WordBytes(id)
            content = content & ResourceBytes(image, Mid$(data, at + 1, size))
        Next i
        data = group
    Else
        problem = PrepareData(entry, data)
        If Len(problem) > 0 Then AddResource = problem: Exit Function
    End If
    entry.Flags = &H1030
    AddResource = SaveContent(path, content & ResourceBytes(entry, data))
End Function

' "BITMAP 101", "ICON logo", "STRING 7", "CUSTOM 5" or "WAVE intro" as a type and
' a name. Returns what is wrong with it, or "".
Public Function ParseResourceName(ByVal text As String, entry As ResourceEntry) As String
    Dim at As Long, kind As String, name As String
    text = Trim$(text)
    at = InStr(text, " ")
    If at = 0 Then
        ParseResourceName = "Write a type and a name, such as BITMAP 101."
        Exit Function
    End If
    kind = UCase$(Left$(text, at - 1))
    name = Trim$(Mid$(text, at + 1))
    entry.Language = 1033
    Select Case kind
    Case "BITMAP": entry.TypeId = TypeBitmap
    Case "ICON": entry.TypeId = TypeIconGroup
    Case "STRING": entry.TypeId = TypeString
    Case "RCDATA": entry.TypeId = 10
    Case Else
        If IsNumeric(kind) Then entry.TypeId = Val(kind) Else entry.TypeName = kind
    End Select
    If IsNumeric(name) Then entry.NameId = Val(name) Else entry.NameText = UCase$(name)
    If entry.TypeId = TypeString And entry.NameId < 1 Then
        ParseResourceName = "A string table has a number: that of its strings by 16, and 1."
    End If
End Function
