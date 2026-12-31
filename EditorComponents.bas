Attribute VB_Name = "EditorComponents"
Option Explicit

' The libraries a project can use: controls (Object=) for the designer's
' toolbox, and type libraries (Reference=). Windows' registry lists those of
' the PC; the control libraries that WFC brings are known without it.

Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExA" ( _
    ByVal root As Long, ByVal path As String, ByVal options As Long, _
    ByVal access As Long, key As Long) As Long
Private Declare Function RegEnumKey Lib "advapi32" Alias "RegEnumKeyA" ( _
    ByVal key As Long, ByVal index As Long, ByVal name As String, _
    ByVal size As Long) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExA" ( _
    ByVal key As Long, ByVal name As String, ByVal reserved As Long, _
    kind As Long, ByVal data As String, size As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal key As Long) As Long
Private Declare Function ExpandEnvironmentStrings Lib "kernel32" _
    Alias "ExpandEnvironmentStringsA" ( _
    ByVal text As String, ByVal result As String, ByVal size As Long) As Long

Private Const ClassesRoot As Long = &H80000000
' WFC's own gauge.
Private Const GaugeLibrary As String = "{7A080CC8-26E2-101B-AEBD-04021C009402}"

Public Type ComponentInfo
    Guid As String          ' of its type library, in upper case
    Version As String       ' "2.0", hexadecimal
    Name As String
    File As String          ' "" when it is not on this PC
    Controls As Boolean     ' it has controls: Object=, otherwise Reference=
    Works As Boolean        ' WFC runs it
End Type

Public Components() As ComponentInfo
Public ComponentCount As Long

Private Sub AddComponent(ByVal guid As String, ByVal version As String, ByVal name As String, _
                         ByVal file As String, ByVal controls As Boolean)
    Dim i As Long
    guid = UCase$(guid)
    For i = 0 To ComponentCount - 1
        If Components(i).Guid = guid And Components(i).Version = version Then
            If Len(Components(i).File) = 0 Then Components(i).File = file
            Exit Sub
        End If
    Next i
    If ComponentCount = 0 Then
        ReDim Components(0 To 63)
    ElseIf ComponentCount > UBound(Components) Then
        ReDim Preserve Components(0 To ComponentCount * 2)
    End If
    Components(ComponentCount).Guid = guid
    Components(ComponentCount).Version = version
    Components(ComponentCount).Name = name
    Components(ComponentCount).File = file
    Components(ComponentCount).Controls = controls
    Components(ComponentCount).Works = Not controls Or _
        (Len(KnownClasses(guid)) > 0 And guid <> GaugeLibrary)
    ComponentCount = ComponentCount + 1
End Sub

' The controls of the libraries that WFC brings.
Private Function KnownClasses(ByVal guid As String) As String
    Select Case UCase$(guid)
    Case "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}"
        KnownClasses = "MSComctlLib.ImageCombo MSComctlLib.ImageList MSComctlLib.ListView " & _
            "MSComctlLib.ProgressBar MSComctlLib.Slider MSComctlLib.StatusBar " & _
            "MSComctlLib.TabStrip MSComctlLib.Toolbar MSComctlLib.TreeView"
    Case "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}"
        KnownClasses = "MSComCtl2.Animation MSComCtl2.DTPicker MSComCtl2.FlatScrollBar " & _
            "MSComCtl2.MonthView MSComCtl2.UpDown"
    Case "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}"
        KnownClasses = "MSComDlg.CommonDialog"
    Case "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}"
        KnownClasses = "MSWinsockLib.Winsock"
    Case GaugeLibrary
        KnownClasses = "GaugeLib.Gauge"
    End Select
End Function

' The file of a control library that is installed with WFC (lib\wfc<name>\
' <version>\<architecture>) or beside it; "" when there is none.
Private Function OwnLibrary(ByVal name As String) As String
    Dim root As Variant, folder As String, version As String, machine As Variant
    ' (The tests want the same answer on every PC.)
    If EditorNumber("Test", "Registry", 1) = 0 Then Exit Function
    folder = FolderOf(EditorExecutable())
    If FileExists(folder & name & ".ocx") Then OwnLibrary = folder & name & ".ocx": Exit Function
    On Error GoTo Missing
    For Each root In Array(folder & "lib\wfc", folder & "..\lib\wfc")
        version = Dir$(root & name & "\*", vbDirectory)
        Do While Len(version) > 0
            For Each machine In Array("x86", "x64", "arm64")
                folder = root & name & "\" & version & "\" & machine & "\" & name & ".ocx"
                If Left$(version, 1) <> "." And FileExists(folder) Then OwnLibrary = folder
            Next machine
            version = Dir$
        Loop
        If Len(OwnLibrary) > 0 Then OwnLibrary = NormalPath(OwnLibrary): Exit Function
    Next root
Missing:
End Function

' Where Windows says the toolbox picture of a class is: `file, number`.
Public Function ToolboxBitmapOf(ByVal classId As String) As String
    If Len(classId) = 0 Or EditorNumber("Test", "Registry", 1) = 0 Then Exit Function
    ToolboxBitmapOf = ClassText("CLSID\" & classId & "\ToolboxBitmap32", &H200)
    If Len(ToolboxBitmapOf) = 0 Then
        ToolboxBitmapOf = ClassText("CLSID\" & classId & "\ToolboxBitmap32", &H100)
    End If
End Function

' Fills Components with the control libraries of the PC, or with every other
' type library.
Public Sub FindComponents(ByVal controls As Boolean)
    ComponentCount = 0
    If controls Then
        AddComponent "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}", "2.0", _
            "Microsoft Windows Common Controls 6.0", "", True
        AddComponent "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}", "2.0", _
            "Microsoft Windows Common Controls-2 6.0", "", True
        AddComponent "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}", "1.2", _
            "Microsoft Common Dialog Control 6.0", "", True
        AddComponent "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}", "1.0", _
            "Microsoft Winsock Control 6.0", "", True
        AddComponent GaugeLibrary, "1.0", "WFC Gauge Control", OwnLibrary("gauge32"), True
        ' (The tests want the same list on every PC.)
        If EditorNumber("Test", "Registry", 1) <> 0 Then
            FindControlLibraries &H200
            FindControlLibraries &H100
        End If
    Else
        FindTypeLibraries
    End If
    SortComponents
End Sub

' A default value under HKEY_CLASSES_ROOT; `view` is &H100 for the 64-bit
' programs of Windows and &H200 for the 32-bit ones.
Private Function ClassText(ByVal path As String, ByVal view As Long) As String
    Dim key(0 To 1) As Long, kind As Long, text As String, size As Long
    If RegOpenKeyEx(ClassesRoot, path, 0, &H20019 Or view, key(0)) <> 0 Then Exit Function
    text = Space$(1024)
    size = Len(text)
    If RegQueryValueEx(key(0), "", 0, kind, text, size) = 0 And size > 1 Then
        text = Left$(text, size - 1)
        If kind = 2 Then text = Expanded(text)
        ClassText = Trim$(Replace(text, vbNullChar, ""))
    End If
    Call RegCloseKey(key(0))
End Function

Private Function Expanded(ByVal text As String) As String
    Dim result As String, n As Long
    result = Space$(1024)
    n = ExpandEnvironmentStrings(text, result, Len(result))
    If n > 1 And n <= Len(result) Then Expanded = Left$(result, n - 1) Else Expanded = text
End Function

' The names of the keys below one, with vbLf between them.
Private Function SubKeys(ByVal path As String, ByVal view As Long) As String()
    Dim key(0 To 1) As Long, i As Long, name As String, names() As String
    names = Split("")
    If RegOpenKeyEx(ClassesRoot, path, 0, &H20019 Or view, key(0)) = 0 Then
        name = Space$(260)
        Do While RegEnumKey(key(0), i, name, Len(name)) = 0
            If i = 0 Then
                ReDim names(0 To 255)
            ElseIf i > UBound(names) Then
                ReDim Preserve names(0 To i * 2)
            End If
            names(i) = Left$(name, InStr(name, vbNullChar) - 1)
            name = Space$(260)
            i = i + 1
        Loop
        Call RegCloseKey(key(0))
        If i > 0 Then ReDim Preserve names(0 To i - 1)
    End If
    SubKeys = names
End Function

' The classes with a Control key say which type library describes them.
Private Sub FindControlLibraries(ByVal view As Long)
    Dim classes() As String, i As Long, guid As String, version As String
    Dim base As String, name As String, seen As String
    Dim all(0 To 1) As Long, key(0 To 1) As Long
    classes = SubKeys("CLSID", view)
    If RegOpenKeyEx(ClassesRoot, "CLSID", 0, &H20019 Or view, all(0)) <> 0 Then Exit Sub
    For i = 0 To UBound(classes)
        ' (There are thousands of classes: from their own key, this is quick.)
        If RegOpenKeyEx(all(0), classes(i) & "\Control", 0, &H20019 Or view, key(0)) = 0 Then
            Call RegCloseKey(key(0))
            base = "CLSID\" & classes(i)
            guid = UCase$(ClassText(base & "\TypeLib", view))
            If Len(guid) > 0 And InStr(seen, guid) = 0 Then
                seen = seen & guid
                version = NewestVersion(guid, view)
                name = ClassText("TypeLib\" & guid & "\" & version, view)
                If Len(version) > 0 And Len(name) > 0 Then
                    AddComponent guid, version, name, LibraryFile(guid, version, view), True
                End If
            End If
        End If
    Next i
    Call RegCloseKey(all(0))
End Sub

Private Function NewestVersion(ByVal guid As String, ByVal view As Long) As String
    Dim versions() As String, i As Long
    versions = SubKeys("TypeLib\" & guid, view)
    For i = 0 To UBound(versions)
        If VersionValue(versions(i)) >= VersionValue(NewestVersion) Then
            NewestVersion = versions(i)
        End If
    Next i
End Function

Private Function VersionValue(ByVal text As String) As Double
    Dim parts() As String
    parts = Split(text & ".0", ".")
    If Len(text) = 0 Then VersionValue = -1: Exit Function
    VersionValue = Val("&H" & parts(0) & "&") * 65536# + Val("&H" & parts(1) & "&")
End Function

' The file of a registered type library, or "".
Public Function LibraryFile(ByVal guid As String, ByVal version As String, _
                            ByVal view As Long) As String
    Dim languages() As String, i As Long, base As String, path As String
    base = "TypeLib\" & guid & "\" & version
    languages = SubKeys(base, view)
    For i = 0 To UBound(languages)
        If IsNumeric("&H" & languages(i)) Then
            path = ClassText(base & "\" & languages(i) & "\win32", view)
            If Len(path) = 0 Then path = ClassText(base & "\" & languages(i) & "\win64", view)
            ' (A library that is not the first in its file has \2 after the name.)
            If FileExists(path) Then LibraryFile = path: Exit Function
        End If
    Next i
End Function

Private Sub FindTypeLibraries()
    Dim guids() As String, i As Long, version As String, name As String, path As String
    guids = SubKeys("TypeLib", 0)
    For i = 0 To UBound(guids)
        version = NewestVersion(guids(i), 0)
        name = ClassText("TypeLib\" & guids(i) & "\" & version, 0)
        path = LibraryFile(guids(i), version, 0)
        If Len(name) > 0 And Len(path) > 0 Then
            AddComponent guids(i), version, name, path, False
        End If
    Next i
End Sub

' By name; those WFC runs come first.
Private Sub SortComponents()
    Dim i As Long, j As Long, item As ComponentInfo
    For i = 1 To ComponentCount - 1
        item = Components(i)
        j = i - 1
        Do While j >= 0
            If SortKey(Components(j)) <= SortKey(item) Then Exit Do
            Components(j + 1) = Components(j)
            j = j - 1
        Loop
        Components(j + 1) = item
    Next i
End Sub

Private Function SortKey(item As ComponentInfo) As String
    SortKey = IIf(item.Works, "0", "1") & LCase$(item.Name)
End Function

' The line a project has for a library that is not asked for by its file.
Public Function ComponentEntry(item As ComponentInfo) As String
    Dim file As String
    file = FileTitle(item.File)
    If Len(file) = 0 Then
        Select Case item.Guid
        Case "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}": file = "MSCOMCTL.OCX"
        Case "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}": file = "MSCOMCT2.OCX"
        Case "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}": file = "COMDLG32.OCX"
        Case "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}": file = "MSWINSCK.OCX"
        Case GaugeLibrary: file = "GAUGE32.OCX"
        End Select
    End If
    If item.Controls Then
        ComponentEntry = "Object=" & item.Guid & "#" & item.Version & "#0; " & file
    Else
        ComponentEntry = "Reference=*\G" & item.Guid & "#" & item.Version & "#0#" & _
            item.File & "#" & item.Name
    End If
End Function

' The controls of the library in an Object= line, as `Library.Control` with
' blanks between them. A file beside the project is looked at first.
Public Function ControlClasses(ByVal value As String, ByVal folder As String) As String
    Dim path As String, at As Long
    at = InStr(value, "}")
    If Left$(value, 1) <> "{" Or at = 0 Then Exit Function
    ControlClasses = KnownClasses(Left$(value, at))
    If Len(ControlClasses) > 0 Then Exit Function
    path = ControlFile(value, folder)
    If Len(path) > 0 Then ControlClasses = ReadControlClasses(path)
End Function

' The file of the library in an Object= line, or "".
Public Function ControlFile(ByVal value As String, ByVal folder As String) As String
    Dim guid As String, version As String, parts() As String, path As String
    guid = UCase$(Left$(value, InStr(value, "}")))
    parts = Split(value, "#")
    If UBound(parts) < 1 Then Exit Function
    version = parts(1)
    If InStr(value, ";") > 0 Then
        path = ResolvePath(folder, Unquote(Trim$(Mid$(value, InStr(value, ";") + 1))))
    End If
    If Not FileExists(path) Then
        path = ""
        If guid = GaugeLibrary Then path = OwnLibrary("gauge32")
    End If
    ' (The tests want the same answer on every PC; a library that only the
    ' registry knows is not one of theirs.)
    If Len(path) = 0 And EditorNumber("Test", "Registry", 1) <> 0 Then
        path = LibraryFile(guid, version, &H200)
        If Len(path) = 0 Then path = LibraryFile(guid, version, &H100)
    End If
    ControlFile = path
End Function

' What a library is called over its buttons in the toolbox.
Public Function LibraryTitle(ByVal name As String) As String
    Select Case LCase$(name)
    Case "mscomctllib": LibraryTitle = "Common Controls"
    Case "mscomctl2": LibraryTitle = "Common Controls-2"
    Case "mscomdlg": LibraryTitle = "Common Dialog"
    Case "mswinsocklib": LibraryTitle = "Winsock"
    Case "gaugelib": LibraryTitle = "WFC Gauge"
    Case Else: LibraryTitle = name
    End Select
End Function

' How big a new control is, in twips; 0 by 0 for one that is not seen when the
' program runs.
Public Sub ControlSize(ByVal kind As String, width As Long, height As Long)
    width = 1440
    height = 900
    Select Case LCase$(kind)
    Case "mscomdlg.commondialog", "mscomctllib.imagelist", "mswinsocklib.winsock"
        width = 0
        height = 0
    Case "mscomctllib.toolbar": width = 3600: height = 630
    Case "mscomctllib.statusbar": width = 3600: height = 375
    Case "mscomctllib.treeview", "mscomctllib.listview": width = 2400: height = 1800
    Case "mscomctllib.tabstrip": width = 3000: height = 2100
    Case "mscomctllib.progressbar", "mscomctllib.slider": width = 2400: height = 375
    Case "mscomctllib.imagecombo", "mscomctl2.dtpicker": width = 1800: height = 330
    Case "mscomctl2.updown": width = 255: height = 375
    Case "mscomctl2.monthview": width = 2700: height = 2370
    Case "mscomctl2.flatscrollbar": width = 1800: height = 255
    End Select
End Sub
