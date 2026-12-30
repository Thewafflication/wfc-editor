VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmComponents
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Components"
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9600
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   9600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ListView lvwLibraries
      Height          =   4560
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   9240
      _ExtentX        =   16298
      _ExtentY        =   8043
      View            =   3
      LabelEdit       =   1
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      _Version        =   393217
      NumItems        =   0
   End
   Begin VB.Label lblAbout
      Height          =   495
      Left            =   180
      TabIndex        =   1
      Top             =   4860
      Width           =   9240
   End
   Begin VB.CommandButton cmdBrowse
      Caption         =   "&Browse..."
      Height          =   375
      Left            =   180
      TabIndex        =   2
      Top             =   5595
      Width           =   1350
   End
   Begin VB.CommandButton cmdChange
      Caption         =   "&Add"
      Height          =   375
      Left            =   6885
      TabIndex        =   3
      Top             =   5595
      Width           =   1290
   End
   Begin VB.CommandButton cmdClose
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   8295
      TabIndex        =   4
      Top             =   5595
      Width           =   1125
   End
End
Attribute VB_Name = "frmComponents"
Attribute VB_PredeclaredId = True
Option Explicit

' Project > Components and Project > References: the libraries of the PC, and
' those the project uses. Add and Remove write the project file at once.

Public Changed As Boolean
Public Report As String             ' what was done last

Private project As String
Private ofControls As Boolean

Public Sub Prepare(ByVal projectPath As String, ByVal controls As Boolean)
    project = projectPath
    ofControls = controls
    Changed = False
    Caption = IIf(controls, "Components", "References") & " - " & FileTitle(projectPath)
    lvwLibraries.ColumnHeaders.Add , "used", "In project", 1000
    lvwLibraries.ColumnHeaders.Add , "name", IIf(controls, "Control library", "Type library"), 4400
    lvwLibraries.ColumnHeaders.Add , "file", "File", 1900
    If controls Then lvwLibraries.ColumnHeaders.Add , "works", "WFC runs it", 1300
    FindComponents controls
    Fill ""
End Sub

' The project's libraries first; `chosen` is the GUID to select.
Private Sub Fill(ByVal chosen As String)
    Dim entries() As KeyEntry, n As Long, i As Long, used As String, pass As Long
    Dim isUsed As Boolean, item As MSComctlLib.ListItem, mine As String
    n = ReadKeyFile(project, entries)
    For i = 0 To n - 1
        Select Case LCase$(entries(i).Key)
        Case "object", "reference": used = used & EntryGuid(entries(i).Value)
        End Select
        If LCase$(entries(i).Key) = IIf(ofControls, "object", "reference") Then
            AddUnknown entries(i).Value
        End If
    Next i
    lvwLibraries.ListItems.Clear
    For pass = 1 To 2
        For i = 0 To ComponentCount - 1
            isUsed = InStr(used, Components(i).Guid) > 0
            If isUsed = (pass = 1) Then
                Set item = lvwLibraries.ListItems.Add(, "c" & CStr(i), IIf(isUsed, "Yes", ""))
                item.SubItems(1) = Components(i).Name
                item.SubItems(2) = FileTitle(Components(i).File)
                If ofControls Then item.SubItems(3) = IIf(Components(i).Works, "Yes", "No")
                If Components(i).Guid = chosen Then mine = item.Key
            End If
        Next i
    Next pass
    lvwLibraries.Tag = CStr(ComponentCount) & " libraries"
    If Len(mine) = 0 And lvwLibraries.ListItems.Count > 0 Then
        mine = lvwLibraries.ListItems(1).Key
    End If
    If Len(mine) > 0 Then
        Set lvwLibraries.SelectedItem = lvwLibraries.ListItems(mine)
        lvwLibraries.SelectedItem.EnsureVisible
    End If
    ShowChosen
End Sub

' A library of the project that the PC does not know is listed as well.
Private Sub AddUnknown(ByVal value As String)
    Dim i As Long, parts() As String, guid As String
    guid = EntryGuid(value)
    For i = 0 To ComponentCount - 1
        If Components(i).Guid = guid Then Exit Sub
    Next i
    parts = Split(value, "#")
    If Len(guid) = 0 Or UBound(parts) < 1 Then Exit Sub
    If ComponentCount = 0 Then
        ReDim Components(0 To 0)
    Else
        ReDim Preserve Components(0 To ComponentCount)
    End If
    Components(ComponentCount).Guid = guid
    Components(ComponentCount).Version = parts(1)
    Components(ComponentCount).Controls = ofControls
    If ofControls Then
        Components(ComponentCount).File = Trim$(Mid$(value, InStr(value, ";") + 1))
        Components(ComponentCount).Name = Components(ComponentCount).File
    Else
        If UBound(parts) >= 3 Then Components(ComponentCount).File = parts(3)
        Components(ComponentCount).Name = parts(UBound(parts))
    End If
    ComponentCount = ComponentCount + 1
End Sub

Private Function ChosenIndex() As Long
    ChosenIndex = -1
    If lvwLibraries.ListItems.Count = 0 Then Exit Function
    If lvwLibraries.SelectedItem Is Nothing Then Exit Function
    ChosenIndex = CLng(Mid$(lvwLibraries.SelectedItem.Key, 2))
End Function

Private Sub ShowChosen()
    Dim i As Long
    i = ChosenIndex()
    cmdChange.Enabled = i >= 0
    lblAbout.Caption = ""
    If i < 0 Then Exit Sub
    cmdChange.Caption = IIf(Len(lvwLibraries.SelectedItem.Text) > 0, "&Remove", "&Add")
    lblAbout.Caption = Components(i).Guid & "  version " & Components(i).Version & vbCrLf & _
        Components(i).File
    If ofControls And Not Components(i).Works Then
        lblAbout.Caption = lblAbout.Caption & "  WFC keeps these controls in the project; " & _
            "only VB6 runs them."
    End If
End Sub

Private Sub lvwLibraries_ItemClick(ByVal Item As MSComctlLib.ListItem)
    ShowChosen
End Sub

Private Sub lvwLibraries_DblClick()
    cmdChange_Click
End Sub

Private Sub cmdChange_Click()
    Dim i As Long, problem As String, what As String
    i = ChosenIndex()
    If i < 0 Then Exit Sub
    If Len(lvwLibraries.SelectedItem.Text) > 0 Then
        problem = RemoveLibrary(project, Components(i).Guid, what, LibraryNameOf(i))
    Else
        problem = AddLibraryLine(project, ComponentEntry(Components(i)), _
                                 Components(i).Name, what)
    End If
    Done problem, what, Components(i).Guid
End Sub

' The name its controls have in a form, before the dot.
Private Function LibraryNameOf(ByVal index As Long) As String
    If ofControls Then
        LibraryNameOf = Split(ControlClasses(Mid$(ComponentEntry(Components(index)), 8), _
                                             FolderOf(project)) & ".", ".")(0)
    End If
End Function

Private Sub cmdBrowse_Click()
    Dim path As String, problem As String, what As String, library As TypeLibrary
    path = frmEditor.PickPath("Add a library", IIf(ofControls, "Controls|*.ocx|", _
        "Type libraries|*.tlb;*.olb;*.dll;*.ocx;*.exe|") & "All files|*.*", "", False)
    If Len(path) = 0 Then Exit Sub
    problem = ReadTypeLibrary(path, library)
    If Len(problem) = 0 Then problem = AddLibrary(project, path, what)
    Done problem, what, UCase$(library.Guid)
End Sub

Private Sub Done(ByVal problem As String, ByVal what As String, ByVal guid As String)
    If Len(problem) = 0 Then
        Changed = True
        Report = UCase$(Left$(what, 1)) & Mid$(what, 2)
        Fill guid
    End If
    lblAbout.Caption = IIf(Len(problem) > 0, problem, Report)
End Sub

Private Sub cmdClose_Click()
    Hide
End Sub
