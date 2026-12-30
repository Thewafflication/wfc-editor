VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmProject
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Project Properties"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   8100
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   8100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.TabStrip tabPages
      Height          =   5190
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7860
      _ExtentX        =   13864
      _ExtentY        =   9155
      _Version        =   393216
   End
   Begin VB.PictureBox picPage
      BorderStyle     =   0  'None
      Height          =   4560
      Index           =   0
      Left            =   240
      ScaleHeight     =   4560
      ScaleWidth      =   7620
      TabIndex        =   48
      TabStop         =   0   'False
      Top             =   570
      Visible         =   0   'False
      Width           =   7620
      Begin VB.Label lblType
         Caption         =   "Project &type"
         Height          =   255
         Left            =   60
         TabIndex        =   1
         Top             =   105
         Width           =   2040
      End
      Begin VB.ComboBox cboType
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   60
         Width           =   5250
      End
      Begin VB.Label lblStartup
         Caption         =   "&Startup object"
         Height          =   255
         Left            =   60
         TabIndex        =   3
         Top             =   555
         Width           =   2040
      End
      Begin VB.ComboBox cboStartup
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   510
         Width           =   5250
      End
      Begin VB.Label lblName
         Caption         =   "Project &name"
         Height          =   255
         Left            =   60
         TabIndex        =   5
         Top             =   1005
         Width           =   2040
      End
      Begin VB.TextBox txtName
         Height          =   330
         Left            =   2160
         TabIndex        =   6
         Top             =   960
         Width           =   5250
      End
      Begin VB.Label lblDescription
         Caption         =   "&Description"
         Height          =   255
         Left            =   60
         TabIndex        =   7
         Top             =   1455
         Width           =   2040
      End
      Begin VB.TextBox txtDescription
         Height          =   330
         Left            =   2160
         TabIndex        =   8
         Top             =   1410
         Width           =   5250
      End
      Begin VB.Label lblHelp
         Caption         =   "&Help file"
         Height          =   255
         Left            =   60
         TabIndex        =   9
         Top             =   1905
         Width           =   2040
      End
      Begin VB.TextBox txtHelp
         Height          =   330
         Left            =   2160
         TabIndex        =   10
         Top             =   1860
         Width           =   5250
      End
      Begin VB.Label lblResource
         Caption         =   "&Resource file"
         Height          =   255
         Left            =   60
         TabIndex        =   11
         Top             =   2355
         Width           =   2040
      End
      Begin VB.TextBox txtResource
         Height          =   330
         Left            =   2160
         TabIndex        =   12
         Top             =   2310
         Width           =   5250
      End
      Begin VB.Label lblCommand
         Caption         =   "Command &line"
         Height          =   255
         Left            =   60
         TabIndex        =   13
         Top             =   2805
         Width           =   2040
      End
      Begin VB.TextBox txtCommand
         Height          =   330
         Left            =   2160
         TabIndex        =   14
         Top             =   2760
         Width           =   5250
      End
      Begin VB.Label lblConstants
         Caption         =   "&Conditional constants"
         Height          =   255
         Left            =   60
         TabIndex        =   15
         Top             =   3255
         Width           =   2040
      End
      Begin VB.TextBox txtConstants
         Height          =   330
         Left            =   2160
         TabIndex        =   16
         Top             =   3210
         Width           =   5250
      End
   End
   Begin VB.PictureBox picPage
      BorderStyle     =   0  'None
      Height          =   4560
      Index           =   1
      Left            =   240
      ScaleHeight     =   4560
      ScaleWidth      =   7620
      TabIndex        =   49
      TabStop         =   0   'False
      Top             =   570
      Visible         =   0   'False
      Width           =   7620
      Begin VB.Label lblExe
         Caption         =   "Program &file"
         Height          =   255
         Left            =   60
         TabIndex        =   17
         Top             =   105
         Width           =   2040
      End
      Begin VB.TextBox txtExe
         Height          =   330
         Left            =   2160
         TabIndex        =   18
         Top             =   60
         Width           =   5250
      End
      Begin VB.Label lblTitle
         Caption         =   "&Title"
         Height          =   255
         Left            =   60
         TabIndex        =   19
         Top             =   555
         Width           =   2040
      End
      Begin VB.TextBox txtTitle
         Height          =   330
         Left            =   2160
         TabIndex        =   20
         Top             =   510
         Width           =   5250
      End
      Begin VB.Label lblIcon
         Caption         =   "&Icon from form"
         Height          =   255
         Left            =   60
         TabIndex        =   21
         Top             =   1005
         Width           =   2040
      End
      Begin VB.ComboBox cboIcon
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   960
         Width           =   5250
      End
      Begin VB.Label lblVersion
         Caption         =   "&Version"
         Height          =   255
         Left            =   60
         TabIndex        =   23
         Top             =   1455
         Width           =   2040
      End
      Begin VB.TextBox txtMajor
         Height          =   330
         Left            =   2160
         TabIndex        =   24
         Top             =   1410
         Width           =   840
      End
      Begin VB.TextBox txtMinor
         Height          =   330
         Left            =   3090
         TabIndex        =   25
         Top             =   1410
         Width           =   840
      End
      Begin VB.TextBox txtRevision
         Height          =   330
         Left            =   4020
         TabIndex        =   26
         Top             =   1410
         Width           =   840
      End
      Begin VB.CheckBox chkAuto
         Caption         =   "A&uto increment"
         Height          =   330
         Left            =   5010
         TabIndex        =   27
         Top             =   1410
         Width           =   2400
      End
      Begin VB.Label lblOptimize
         Caption         =   "Ma&chine code"
         Height          =   255
         Left            =   60
         TabIndex        =   28
         Top             =   1905
         Width           =   2040
      End
      Begin VB.ComboBox cboOptimize
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   29
         Top             =   1860
         Width           =   5250
      End
      Begin VB.Label lblTarget
         Caption         =   "&Processor"
         Height          =   255
         Left            =   60
         TabIndex        =   30
         Top             =   2355
         Width           =   2040
      End
      Begin VB.ComboBox cboTarget
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   31
         Top             =   2310
         Width           =   5250
      End
   End
   Begin VB.PictureBox picPage
      BorderStyle     =   0  'None
      Height          =   4560
      Index           =   2
      Left            =   240
      ScaleHeight     =   4560
      ScaleWidth      =   7620
      TabIndex        =   50
      TabStop         =   0   'False
      Top             =   570
      Visible         =   0   'False
      Width           =   7620
      Begin VB.Label lblCompany
         Caption         =   "&Company"
         Height          =   255
         Left            =   60
         TabIndex        =   32
         Top             =   105
         Width           =   2040
      End
      Begin VB.TextBox txtCompany
         Height          =   330
         Left            =   2160
         TabIndex        =   33
         Top             =   60
         Width           =   5250
      End
      Begin VB.Label lblProduct
         Caption         =   "&Product"
         Height          =   255
         Left            =   60
         TabIndex        =   34
         Top             =   555
         Width           =   2040
      End
      Begin VB.TextBox txtProduct
         Height          =   330
         Left            =   2160
         TabIndex        =   35
         Top             =   510
         Width           =   5250
      End
      Begin VB.Label lblFileText
         Caption         =   "&File description"
         Height          =   255
         Left            =   60
         TabIndex        =   36
         Top             =   1005
         Width           =   2040
      End
      Begin VB.TextBox txtFileText
         Height          =   330
         Left            =   2160
         TabIndex        =   37
         Top             =   960
         Width           =   5250
      End
      Begin VB.Label lblCopyright
         Caption         =   "Copy&right"
         Height          =   255
         Left            =   60
         TabIndex        =   38
         Top             =   1455
         Width           =   2040
      End
      Begin VB.TextBox txtCopyright
         Height          =   330
         Left            =   2160
         TabIndex        =   39
         Top             =   1410
         Width           =   5250
      End
      Begin VB.Label lblTrademarks
         Caption         =   "&Trademarks"
         Height          =   255
         Left            =   60
         TabIndex        =   40
         Top             =   1905
         Width           =   2040
      End
      Begin VB.TextBox txtTrademarks
         Height          =   330
         Left            =   2160
         TabIndex        =   41
         Top             =   1860
         Width           =   5250
      End
      Begin VB.Label lblComments
         Caption         =   "Co&mments"
         Height          =   255
         Left            =   60
         TabIndex        =   42
         Top             =   2355
         Width           =   2040
      End
      Begin VB.TextBox txtComments
         Height          =   330
         Left            =   2160
         TabIndex        =   43
         Top             =   2310
         Width           =   5250
      End
   End
   Begin VB.PictureBox picPage
      BorderStyle     =   0  'None
      Height          =   4560
      Index           =   3
      Left            =   240
      ScaleHeight     =   4560
      ScaleWidth      =   7620
      TabIndex        =   51
      TabStop         =   0   'False
      Top             =   570
      Visible         =   0   'False
      Width           =   7620
      Begin MSComctlLib.ListView lvwLines
         Height          =   3900
         Left            =   60
         TabIndex        =   44
         Top             =   60
         Width           =   7440
         _ExtentX        =   13123
         _ExtentY        =   6879
         View            =   3
         LabelEdit       =   1
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         _Version        =   393217
         NumItems        =   0
      End
      Begin VB.TextBox txtKey
         Height          =   330
         Left            =   60
         TabIndex        =   45
         ToolTipText     =   "The key of a line: Name, or one of your own"
         Top             =   4065
         Width           =   2040
      End
      Begin VB.TextBox txtValue
         Height          =   330
         Left            =   2160
         TabIndex        =   46
         ToolTipText     =   "Its value; an empty one takes the line away"
         Top             =   4065
         Width           =   4260
      End
      Begin VB.CommandButton cmdSet
         Caption         =   "&Set"
         Height          =   375
         Left            =   6510
         TabIndex        =   47
         Top             =   4050
         Width           =   990
      End
   End
   Begin VB.Label lblStatus
      Height          =   375
      Left            =   120
      TabIndex        =   52
      Top             =   5535
      Width           =   5100
   End
   Begin VB.CommandButton cmdOK
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   5460
      TabIndex        =   53
      Top             =   5475
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancel
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6780
      TabIndex        =   54
      Top             =   5475
      Width           =   1200
   End
End
Attribute VB_Name = "frmProject"
Attribute VB_PredeclaredId = True
Option Explicit

' Project > Properties: the settings of a project file (.vbp). Three pages have
' the usual ones, as VB6 does; the last shows every line of the file, for the
' rest. `Text` is the project's text, with what OK changed.

Public Accepted As Boolean
Public Text As String

Private path As String
Private working As String           ' the text with what the last page changed

Public Sub Prepare(ByVal projectPath As String, ByVal projectText As String)
    Dim i As Long
    path = projectPath
    working = projectText
    Accepted = False
    Caption = "Project Properties - " & FileTitle(path)
    tabPages.Tabs.Clear
    tabPages.Tabs.Add , "general", "General"
    tabPages.Tabs.Add , "make", "Make"
    tabPages.Tabs.Add , "version", "Version Information"
    tabPages.Tabs.Add , "lines", "All Lines"
    lvwLines.ColumnHeaders.Add , "key", "Key", 2100
    lvwLines.ColumnHeaders.Add , "value", "Value", 5000
    For i = 0 To 3
        cboType.AddItem Choose(i + 1, "Standard EXE", "ActiveX EXE", "ActiveX DLL", "ActiveX Control")
    Next i
    For i = 0 To 2
        cboOptimize.AddItem Choose(i + 1, "Fast code", "Small code", "No optimization")
    Next i
    cboOptimize.AddItem "P-code"
    cboTarget.AddItem "That of the compiler"
    cboTarget.AddItem "x86"
    cboTarget.AddItem "x64"
    cboTarget.AddItem "arm64"
    ShowSettings
    ShowPage 0
End Sub

' The value of a line of the project; `quoted` ones without their quotes.
Private Function Setting(ByVal key As String) As String
    Setting = Unquote(RawSetting(key))
End Function

Private Function RawSetting(ByVal key As String) As String
    Dim lines() As String, i As Long
    lines = Split(Replace(working, vbCr, ""), vbLf)
    For i = 0 To UBound(lines)
        If Left$(lines(i), 1) = "[" Then Exit Function
        If KeyOfLine(lines(i)) = LCase$(key) Then
            RawSetting = Trim$(Mid$(lines(i), InStr(lines(i), "=") + 1))
        End If
    Next i
End Function

Private Sub ShowSettings()
    Dim lines() As String, i As Long, key As String, value As String, name As String
    Dim startup As String, icon As String, item As MSComctlLib.ListItem
    startup = Setting("Startup")
    icon = Setting("IconForm")
    cboStartup.Clear
    cboIcon.Clear
    cboStartup.AddItem "Sub Main"
    cboIcon.AddItem "(None)"
    lvwLines.ListItems.Clear
    lines = Split(Replace(working, vbCr, ""), vbLf)
    For i = 0 To UBound(lines)
        If Left$(lines(i), 1) = "[" Then Exit For
        key = KeyOfLine(lines(i))
        If Len(key) > 0 Then
            value = Mid$(lines(i), InStr(lines(i), "=") + 1)
            Set item = lvwLines.ListItems.Add(, , Left$(lines(i), InStr(lines(i), "=") - 1))
            item.SubItems(1) = value
            If key = "form" Then
                name = FormName(value)
                If Len(name) > 0 Then
                    cboStartup.AddItem name
                    cboIcon.AddItem name
                End If
            End If
        End If
    Next i
    cboStartup.AddItem "(None)"
    SelectText cboStartup, startup
    SelectText cboIcon, icon
    Select Case LCase$(Setting("Type"))
    Case "oleexe": cboType.ListIndex = 1
    Case "oledll": cboType.ListIndex = 2
    Case "control": cboType.ListIndex = 3
    Case Else: cboType.ListIndex = 0
    End Select
    txtName.Text = Setting("Name")
    txtDescription.Text = Setting("Description")
    txtHelp.Text = Setting("HelpFile")
    txtResource.Text = Setting("ResFile32")
    txtCommand.Text = Setting("Command32")
    txtConstants.Text = Setting("CondComp")
    txtExe.Text = Setting("ExeName32")
    txtTitle.Text = Setting("Title")
    txtMajor.Text = Setting("MajorVer")
    txtMinor.Text = Setting("MinorVer")
    txtRevision.Text = Setting("RevisionVer")
    chkAuto.Value = IIf(Val(Setting("AutoIncrementVer")) <> 0, 1, 0)
    If Val(Setting("CompilationType")) <> 0 Then
        cboOptimize.ListIndex = 3
    ElseIf Val(Setting("OptimizationType")) > 2 Then
        cboOptimize.ListIndex = 0
    Else
        cboOptimize.ListIndex = Val(Setting("OptimizationType"))
    End If
    cboTarget.ListIndex = 0
    SelectText cboTarget, LCase$(Setting("WfcTarget"))
    txtCompany.Text = Setting("VersionCompanyName")
    txtProduct.Text = Setting("VersionProductName")
    txtFileText.Text = Setting("VersionFileDescription")
    txtCopyright.Text = Setting("VersionLegalCopyright")
    txtTrademarks.Text = Setting("VersionLegalTrademarks")
    txtComments.Text = Setting("VersionComments")
End Sub

Private Sub SelectText(ByVal box As ComboBox, ByVal text As String)
    Dim i As Long
    For i = 0 To box.ListCount - 1
        If LCase$(box.List(i)) = LCase$(text) Then box.ListIndex = i: Exit Sub
    Next i
    If box.Name = "cboTarget" Then Exit Sub
    If Len(text) > 0 And box.Name = "cboStartup" Then
        box.AddItem text
        box.ListIndex = box.ListCount - 1
    Else
        box.ListIndex = IIf(box.Name = "cboStartup", box.ListCount - 1, 0)
    End If
End Sub

' The name of the form in a file of the project.
Private Function FormName(ByVal value As String) As String
    FormName = ModuleName(ResolvePath(FolderOf(path), Unquote(MemberFile(value))))
End Function

Private Sub ShowPage(ByVal index As Long)
    Dim i As Long
    For i = 0 To 3
        picPage(i).Visible = i = index
        If i = index Then picPage(i).ZOrder 0
    Next i
End Sub

' What the first pages say goes into the text before the last one shows it, and
' the other way round.
Private Sub tabPages_Click()
    Dim index As Long
    index = tabPages.SelectedItem.Index - 1
    If index = 3 And Not picPage(3).Visible Then
        TakeSettings
        ShowSettings
    End If
    ShowPage index
End Sub

Private Sub Keep(ByVal key As String, ByVal value As String, ByVal quotes As Boolean)
    If value = Setting(key) Then Exit Sub
    If quotes And Len(value) > 0 Then value = """" & value & """"
    working = WithProjectKey(working, key, value)
End Sub

Private Sub TakeSettings()
    Dim value As String
    value = Choose(cboType.ListIndex + 1, "Exe", "OleExe", "OleDll", "Control")
    If LCase$(value) <> LCase$(Setting("Type")) Then Keep "Type", value, False
    If cboStartup.Text <> "(None)" Or Len(Setting("Startup")) > 0 Then
        Keep "Startup", cboStartup.Text, True
    End If
    Keep "IconForm", IIf(cboIcon.ListIndex = 0, "", cboIcon.Text), True
    Keep "Name", Trim$(txtName.Text), True
    Keep "Description", txtDescription.Text, True
    Keep "HelpFile", txtHelp.Text, True
    Keep "ResFile32", Trim$(txtResource.Text), True
    Keep "Command32", txtCommand.Text, True
    Keep "CondComp", txtConstants.Text, True
    Keep "ExeName32", Trim$(txtExe.Text), True
    Keep "Title", txtTitle.Text, True
    Keep "MajorVer", Trim$(txtMajor.Text), False
    Keep "MinorVer", Trim$(txtMinor.Text), False
    Keep "RevisionVer", Trim$(txtRevision.Text), False
    If chkAuto.Value <> Val(Setting("AutoIncrementVer")) Then
        Keep "AutoIncrementVer", CStr(chkAuto.Value), False
    End If
    If cboOptimize.ListIndex = 3 Then
        If Val(Setting("CompilationType")) = 0 Then Keep "CompilationType", "-1", False
    Else
        If Val(Setting("CompilationType")) <> 0 Then Keep "CompilationType", "0", False
        If cboOptimize.ListIndex <> Val(Setting("OptimizationType")) Then
            Keep "OptimizationType", CStr(cboOptimize.ListIndex), False
        End If
    End If
    Keep "WfcTarget", IIf(cboTarget.ListIndex = 0, "", cboTarget.Text), False
    Keep "VersionCompanyName", txtCompany.Text, True
    Keep "VersionProductName", txtProduct.Text, True
    Keep "VersionFileDescription", txtFileText.Text, True
    Keep "VersionLegalCopyright", txtCopyright.Text, True
    Keep "VersionLegalTrademarks", txtTrademarks.Text, True
    Keep "VersionComments", txtComments.Text, True
End Sub

Private Sub lvwLines_ItemClick(ByVal Item As MSComctlLib.ListItem)
    txtKey.Text = Item.Text
    txtValue.Text = Item.SubItems(1)
    ' (Lines such as Form= come more than once: the tree has commands for them.)
    cmdSet.Enabled = Not IsRepeated(Item.Text)
End Sub

Private Function IsRepeated(ByVal key As String) As Boolean
    Select Case LCase$(Trim$(key))
    Case "form", "module", "class", "usercontrol", "propertypage", "userdocument", _
         "designer", "relateddoc", "reference", "object"
        IsRepeated = True
    End Select
End Function

Private Sub txtKey_Change()
    cmdSet.Enabled = Len(Trim$(txtKey.Text)) > 0 And Not IsRepeated(txtKey.Text)
End Sub

Private Sub cmdSet_Click()
    working = WithProjectKey(working, Trim$(txtKey.Text), Trim$(txtValue.Text))
    ShowSettings
End Sub

Private Function Problem() As String
    Dim name As String, i As Long
    name = Trim$(txtName.Text)
    If Len(name) > 0 Then
        If Not Left$(name, 1) Like "[A-Za-z]" Then Problem = "The name starts with a letter."
        For i = 2 To Len(name)
            If Not Mid$(name, i, 1) Like "[A-Za-z0-9_]" Then
                Problem = "The name has letters, digits and _ only."
            End If
        Next i
    End If
    If Not GoodNumber(txtMajor.Text) Or Not GoodNumber(txtMinor.Text) Or _
       Not GoodNumber(txtRevision.Text) Then Problem = "A version has numbers from 0 to 9999."
End Function

Private Function GoodNumber(ByVal text As String) As Boolean
    text = Trim$(text)
    GoodNumber = Len(text) = 0 Or (Len(text) < 5 And Not text Like "*[!0-9]*")
End Function

Private Sub cmdOK_Click()
    lblStatus.Caption = Problem()
    If Len(lblStatus.Caption) > 0 Then Exit Sub
    TakeSettings
    Text = working
    Accepted = True
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub
