VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmRecords
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Binary Data"
   ClientHeight    =   6600
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   10800
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   10800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ListView lvwRecords
      Height          =   4875
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   6120
      _ExtentX        =   10795
      _ExtentY        =   8599
      View            =   3
      LabelEdit       =   1
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      _Version        =   393217
      NumItems        =   0
   End
   Begin VB.PictureBox picPreview
      BackColor       =   &H80000005&
      Height          =   4875
      Left            =   6480
      ScaleHeight     =   4815
      ScaleWidth      =   4080
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   180
      Width           =   4140
      Begin VB.Image imgPreview
         Height          =   900
         Left            =   120
         Top             =   120
         Width           =   900
      End
   End
   Begin VB.TextBox txtPreview
      BeginProperty Font
         Name            =   "Consolas"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4875
      Left            =   6480
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   2
      Top             =   180
      Visible         =   0   'False
      Width           =   4140
   End
   Begin VB.CommandButton cmdExtract
      Caption         =   "&Save As..."
      Height          =   375
      Left            =   180
      TabIndex        =   3
      Top             =   5190
      Width           =   1230
   End
   Begin VB.CommandButton cmdReplace
      Caption         =   "&Replace..."
      Height          =   375
      Left            =   1500
      TabIndex        =   4
      Top             =   5190
      Width           =   1230
   End
   Begin VB.CommandButton cmdClear
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2820
      TabIndex        =   5
      Top             =   5190
      Width           =   1230
   End
   Begin VB.CommandButton cmdApply
      Caption         =   "Apply &Text"
      Height          =   375
      Left            =   9390
      TabIndex        =   6
      Top             =   5190
      Width           =   1230
   End
   Begin VB.Label lblAdd
      Caption         =   "&New:"
      Height          =   255
      Left            =   180
      TabIndex        =   7
      Top             =   5760
      Width           =   540
   End
   Begin VB.TextBox txtAdd
      Height          =   330
      Left            =   750
      TabIndex        =   8
      Top             =   5715
      Width           =   3300
   End
   Begin VB.CommandButton cmdAdd
      Caption         =   "&Add File..."
      Height          =   375
      Left            =   4140
      TabIndex        =   9
      Top             =   5692
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   9390
      TabIndex        =   10
      Top             =   5692
      Width           =   1230
   End
   Begin VB.Label lblStatus
      Height          =   255
      Left            =   180
      TabIndex        =   11
      Top             =   6225
      Width           =   10440
   End
End
Attribute VB_Name = "frmRecords"
Attribute VB_PredeclaredId = True
Option Explicit

' The binary files of a project: what a form keeps in its .frx (.ctx, .pgx,
' .dox), by property, and the resources of a .res file. A picture is shown, a
' text or list can be written over; every other kind is shown in hexadecimal.
' Each change is written at once.

Public Changed As Boolean

Private shownPath As String         ' the form file, or the resource file
Private ofResources As Boolean

Public Function Prepare(ByVal path As String) As Boolean
    Select Case ExtensionOf(path)
    Case "frx", "ctx", "pgx", "dox", "dsx": path = TextFileFor(path)
    End Select
    If Not FileExists(path) Then Exit Function
    shownPath = path
    ofResources = ExtensionOf(path) = "res"
    Changed = False
    Caption = "Binary Data - " & FileTitle(path)
    lvwRecords.ColumnHeaders.Add , "name", IIf(ofResources, "Resource", "Property"), 2100
    lvwRecords.ColumnHeaders.Add , "content", "Content", 3700
    txtAdd.ToolTipText = IIf(ofResources, "A type and a name, such as BITMAP 101", _
        "A property that a file is to fill, such as Picture1.Picture")
    Fill ""
    Prepare = True
End Function

' `chosen` is the entry to select; "*" is the last one.
Private Sub Fill(ByVal chosen As String)
    Dim i As Long
    lvwRecords.ListItems.Clear
    If ofResources Then FillResources Else FillProperties
    If lvwRecords.ListItems.Count > 0 Then
        Set lvwRecords.SelectedItem = lvwRecords.ListItems(1)
    End If
    lvwRecords.Tag = CStr(lvwRecords.ListItems.Count) & " entries"
    For i = 1 To lvwRecords.ListItems.Count
        If lvwRecords.ListItems(i).Text = chosen Or _
           (chosen = "*" And i = lvwRecords.ListItems.Count) Then
            Set lvwRecords.SelectedItem = lvwRecords.ListItems(i)
            lvwRecords.SelectedItem.EnsureVisible
        End If
    Next i
    ShowChosen
End Sub

Private Sub FillProperties()
    Dim objects() As FormObject, objectCount As Long, item As MSComctlLib.ListItem
    Dim refs() As BinaryReference, refCount As Long, i As Long, name As String
    Dim one() As BinaryReference, records() As BinaryRecord, size As Long
    If Not ReadFormFile(shownPath, objects, objectCount, refs, refCount) Then Exit Sub
    ReDim one(0 To 0)
    For i = 0 To refCount - 1
        name = refs(i).ObjectName
        If Len(refs(i).ObjectIndex) > 0 Then name = name & "(" & refs(i).ObjectIndex & ")"
        Set item = lvwRecords.ListItems.Add(, , name & "." & refs(i).PropertyName)
        size = ReadFileBytes(ResolvePath(FolderOf(shownPath), refs(i).FileName))
        If size < 0 Then
            item.SubItems(1) = refs(i).FileName & " is missing"
        Else
            one(0) = refs(i)
            If ReadBinaryRecords(size, one, 1, True, records) > 0 Then
                item.SubItems(1) = records(0).Detail
                If Len(records(0).Problem) > 0 Then item.SubItems(1) = records(0).Problem
            End If
        End If
    Next i
End Sub

Private Sub FillResources()
    Dim entries() As ResourceEntry, count As Long, problem As String, i As Long
    Dim item As MSComctlLib.ListItem, text As String
    count = ReadResources(ReadFileBytes(shownPath), entries, problem)
    For i = 0 To count - 1
        text = entries(i).TypeName
        If Len(text) = 0 Then text = ResourceTypeName(entries(i).TypeId)
        text = text & " " & IIf(Len(entries(i).NameText) > 0, entries(i).NameText, _
                                CStr(entries(i).NameId))
        Set item = lvwRecords.ListItems.Add(, , text)
        text = DescribeResource(entries(i))
        If Len(text) > 0 Then text = text & ", "
        item.SubItems(1) = text & CStr(entries(i).DataSize) & " bytes"
    Next i
    If Len(problem) > 0 Then lblStatus.Caption = problem
End Sub

' The selected line, from 0; -1 for none.
Private Function ChosenIndex() As Long
    ChosenIndex = -1
    If lvwRecords.ListItems.Count = 0 Then Exit Function
    If lvwRecords.SelectedItem Is Nothing Then Exit Function
    ChosenIndex = lvwRecords.SelectedItem.Index - 1
End Function

' Writes the selected record to a file; `what` is its kind.
Private Function Extract(ByVal path As String, what As String) As String
    Dim data As String
    If ofResources Then
        Extract = ExtractResource(shownPath, ChosenIndex(), data)
        If Len(Extract) > 0 Then Exit Function
        what = "data"
        If Left$(lvwRecords.SelectedItem.Text, 7) = "STRING " Then what = "text"
        If Len(ImageKind(data)) > 0 Then what = "image"
        If Not WriteFileText(path, data) Then Extract = FileTitle(path) & " cannot be written"
    Else
        Extract = ExtractRecord(shownPath, lvwRecords.SelectedItem.Text, path, what)
    End If
End Function

Private Sub ShowChosen()
    Dim path As String, what As String, problem As String, data As String
    Dim some As Boolean, editable As Boolean, shown As Boolean
    some = ChosenIndex() >= 0
    cmdExtract.Enabled = some
    cmdReplace.Enabled = some
    cmdClear.Enabled = some
    Set imgPreview.Picture = LoadPicture()
    txtPreview.Text = ""
    If some Then
        path = EditorTempName(".tmp")
        problem = Extract(path, what)
        If Len(problem) > 0 Then
            lblStatus.Caption = problem
        ElseIf Left$(what, 5) = "image" Then
            shown = ShowPicture(path)
        ElseIf ReadFileText(path, data) Then
            editable = Left$(what, 4) = "text" Or Left$(what, 4) = "list" Or _
                Left$(what, 4) = "item"
            If editable Then txtPreview.Text = data
        End If
        If Not shown And Not editable And Len(problem) = 0 Then
            txtPreview.Text = HexLines(path)
        End If
        On Error Resume Next
        Kill path
    End If
    picPreview.Visible = shown Or Not some
    txtPreview.Visible = Not picPreview.Visible
    txtPreview.Locked = Not editable
    cmdApply.Enabled = editable
End Sub

' The picture at its size, or smaller when the box has no room for it.
Private Function ShowPicture(ByVal path As String) As Boolean
    Dim factor As Double, width As Single, height As Single
    On Error GoTo Unknown
    imgPreview.Stretch = False
    Set imgPreview.Picture = LoadPicture(path)
    width = imgPreview.Width
    height = imgPreview.Height
    factor = 1
    If width > picPreview.ScaleWidth - 240 Then factor = (picPreview.ScaleWidth - 240) / width
    If height * factor > picPreview.ScaleHeight - 240 Then
        factor = (picPreview.ScaleHeight - 240) / height
    End If
    If factor < 1 Then
        imgPreview.Stretch = True
        imgPreview.Width = width * factor
        imgPreview.Height = height * factor
    End If
    ShowPicture = True
Unknown:
End Function

' The first two thousand bytes of a file in hexadecimal.
Private Function HexLines(ByVal path As String) As String
    Dim size As Long, at As Long, i As Long, row As String
    size = ReadFileBytes(path)
    For at = 0 To IIf(size > 2048, 2047, size - 1) Step 8
        row = HexOffset(at) & " "
        For i = at To at + 7
            If i < size Then row = row & " " & HexByte(ByteAt(i)) Else row = row & "   "
        Next i
        HexLines = HexLines & row & "  " & PrintableBytes(at, _
            IIf(at + 8 > size, size - at, 8)) & vbCrLf
    Next at
    If size > 2048 Then HexLines = HexLines & "... " & CStr(size) & " bytes"
End Function

Private Sub lvwRecords_ItemClick(ByVal Item As MSComctlLib.ListItem)
    lblStatus.Caption = ""
    ShowChosen
End Sub

Private Sub cmdExtract_Click()
    Dim path As String, what As String, problem As String
    path = frmEditor.PickPath("Save the data as", "All files|*.*", _
        Replace(lvwRecords.SelectedItem.Text, " ", "-") & SuffixOfChosen(), True, "")
    If Len(path) = 0 Then Exit Sub
    problem = Extract(path, what)
    lblStatus.Caption = IIf(Len(problem) > 0, problem, "Saved " & path & ".")
End Sub

' The extension that goes with the bytes.
Private Function SuffixOfChosen() As String
    Dim path As String, what As String, data As String
    path = EditorTempName(".tmp")
    If Len(Extract(path, what)) = 0 Then
        If ReadFileText(path, data) Then
            Select Case LCase$(Left$(ImageKind(data), 3))
            Case "bit": SuffixOfChosen = ".bmp"
            Case "ico": SuffixOfChosen = ".ico"
            Case "cur": SuffixOfChosen = ".cur"
            Case "gif": SuffixOfChosen = ".gif"
            Case "jpe": SuffixOfChosen = ".jpg"
            Case "met": SuffixOfChosen = ".wmf"
            Case "enh": SuffixOfChosen = ".emf"
            Case Else
                SuffixOfChosen = ".bin"
                If Left$(what, 4) = "text" Or Left$(what, 4) = "list" Then SuffixOfChosen = ".txt"
            End Select
        End If
        On Error Resume Next
        Kill path
    End If
End Function

Private Function PickInput() As String
    PickInput = frmEditor.PickPath("The file with the new data", "All files|*.*|" & _
        "Pictures|*.bmp;*.ico;*.cur;*.gif;*.jpg;*.wmf;*.emf|Text|*.txt", "", False)
End Function

' The selected record gets the content of a file.
Private Sub TakeFile(ByVal path As String)
    Dim problem As String, what As String, data As String
    If ofResources Then
        If ReadFileText(path, data) Then
            problem = ReplaceResource(shownPath, ChosenIndex(), data)
        Else
            problem = FileTitle(path) & " cannot be read"
        End If
        what = "Replaced " & lvwRecords.SelectedItem.Text & "."
    Else
        problem = ReplaceRecord(shownPath, lvwRecords.SelectedItem.Text, path, what)
    End If
    Done problem, what, lvwRecords.SelectedItem.Text
End Sub

Private Sub cmdReplace_Click()
    Dim path As String
    path = PickInput()
    If Len(path) > 0 Then TakeFile path
End Sub

Private Sub cmdApply_Click()
    Dim path As String
    path = EditorTempName(".txt")
    If Not WriteFileText(path, txtPreview.Text) Then
        lblStatus.Caption = "Cannot write to the folder for temporary files."
        Exit Sub
    End If
    TakeFile path
    On Error Resume Next
    Kill path
End Sub

Private Sub cmdClear_Click()
    Dim problem As String, what As String, name As String
    name = lvwRecords.SelectedItem.Text
    If MsgBox("Delete " & name & " from the file?", vbYesNo Or vbQuestion, _
              "WFC Editor") <> vbYes Then Exit Sub
    If ofResources Then
        problem = RemoveResource(shownPath, ChosenIndex())
        what = "Deleted " & name & "."
    Else
        problem = ClearRecord(shownPath, name, what)
    End If
    Done problem, what, ""
End Sub

Private Sub cmdAdd_Click()
    Dim path As String, problem As String, what As String, data As String
    Dim entry As ResourceEntry, name As String
    name = Trim$(txtAdd.Text)
    If ofResources Then
        problem = ParseResourceName(name, entry)
    ElseIf InStr(name, ".") = 0 Then
        problem = "Write a property, such as Picture1.Picture."
    End If
    If Len(problem) = 0 Then
        path = PickInput()
        If Len(path) = 0 Then Exit Sub
        If Not ofResources Then
            problem = AddRecord(shownPath, name, path, what)
        ElseIf ReadFileText(path, data) Then
            problem = AddResource(shownPath, entry, data)
            what = "Added " & UCase$(name) & "."
        Else
            problem = FileTitle(path) & " cannot be read"
        End If
    End If
    Done problem, what, IIf(ofResources, "*", name)
    If Len(problem) = 0 Then txtAdd.Text = ""
End Sub

Private Sub Done(ByVal problem As String, ByVal what As String, ByVal chosen As String)
    If Len(problem) = 0 Then
        Changed = True
        Fill chosen
        lblStatus.Caption = what
    Else
        lblStatus.Caption = problem
    End If
End Sub

Private Sub cmdClose_Click()
    Hide
End Sub
