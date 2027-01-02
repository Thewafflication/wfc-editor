VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmEditor
   Caption         =   "WFC Editor"
   Icon            =   "WfcEditorForm.frx":0000
   ClientHeight    =   10350
   ClientWidth     =   13200
   ScaleHeight     =   10350
   ScaleWidth      =   13200
   StartUpPosition =   2
   Begin VB.Timer tmrShells
      Interval        =   30
      Enabled         =   0
   End
   Begin VB.Timer tmrMenu
      Enabled         =   0
      Interval        =   10
      Left            =   120
      Top             =   120
   End
   Begin VB.Timer tmrLint
      Interval        =   500
      Enabled         =   0
      Left            =   0
      Top             =   0
   End
   Begin VB.Timer tmrGit
      Interval        =   100
      Enabled         =   0
      Left            =   0
      Top             =   0
   End
   Begin VB.Timer tmrMargin
      Interval        =   30
      Enabled         =   0
   End
   Begin VB.Timer tmrBuild
      Interval        =   75
      Enabled         =   0
   End
   Begin MSComDlg.CommonDialog dlgFile
      Left            =   12540
      Top             =   7470
   End
   Begin MSComctlLib.ImageList imlFiles
      Left            =   120
      Top             =   120
      ImageWidth      =   16
      ImageHeight     =   16
      _Version        =   393216
   End
   Begin VB.PictureBox picIcon
      Left            =   120
      Top             =   120
      Width           =   240
      Height          =   240
      BorderStyle     =   0
      BackColor       =   &H80000005&
      ScaleMode       =   3
      AutoRedraw      =   -1
      TabStop         =   0
      Visible         =   0
   End
   Begin VB.PictureBox picTools
      Left            =   0
      Top             =   0
      Width           =   4650
      Height          =   390
      BorderStyle     =   0
      ScaleMode       =   3
      AutoRedraw      =   -1
      TabStop         =   0
   End
   Begin VB.PictureBox paneFiles
      Left            =   120
      Top             =   1785
      Width           =   2115
      Height          =   5940
      BorderStyle     =   0
      TabStop         =   0
      Begin VB.PictureBox gripFiles
         Left            =   0
         Top             =   0
         Width           =   2115
         Height          =   300
         BorderStyle     =   0
         BackColor       =   &H00E4DDD1&
         AutoRedraw      =   -1
         TabStop         =   0
      End
      Begin MSComctlLib.TreeView tvwFiles
         Left            =   0
         Top             =   360
         Width           =   2115
         Height          =   5190
         TabIndex        =   8
         _Version        =   393217
         HideSelection   =   0   'False
         Indentation     =   300
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         Appearance      =   1
      End
      Begin VB.CommandButton cmdLink
         Left            =   0
         Top             =   5580
         Width           =   1020
         Height          =   330
         TabIndex        =   9
         Caption         =   "Add file..."
      End
      Begin VB.CommandButton cmdUnlink
         Left            =   1095
         Top             =   5580
         Width           =   960
         Height          =   330
         TabIndex        =   10
         Caption         =   "Remove"
      End
   End
   Begin VB.PictureBox paneInspector
      Left            =   10560
      Top             =   1785
      Width           =   2520
      Height          =   5940
      BorderStyle     =   0
      TabStop         =   0
      Begin VB.PictureBox gripInspector
         Left            =   0
         Top             =   0
         Width           =   2520
         Height          =   300
         BorderStyle     =   0
         BackColor       =   &H00E4DDD1&
         AutoRedraw      =   -1
         TabStop         =   0
      End
      Begin VB.ComboBox cboObjects
         Left            =   0
         Top             =   345
         Width           =   2520
         Height          =   315
         TabIndex        =   17
         Style           =   2
         ToolTipText     =   "The form and its controls"
      End
      Begin VB.PictureBox picProperties
         Left            =   0
         Top             =   720
         Width           =   2265
         Height          =   4900
         TabIndex        =   18
         BorderStyle     =   0
         BackColor       =   &H80000005&
         ScaleMode       =   3
         AutoRedraw      =   -1
         Begin VB.TextBox txtProperty
            Left            =   0
            Top             =   0
            Width           =   60
            Height          =   20
            TabIndex        =   19
            BorderStyle     =   0
            Visible         =   0
         End
         Begin VB.ComboBox cboProperty
            Left            =   0
            Top             =   0
            Width           =   60
            Height          =   315
            TabIndex        =   20
            Style           =   2
            Visible         =   0
         End
         Begin VB.CommandButton cmdProperty
            Left            =   0
            Top             =   0
            Width           =   20
            Height          =   20
            TabIndex        =   21
            Caption         =   "..."
            Visible         =   0
         End
      End
      Begin VB.VScrollBar vsbProperties
         Left            =   2265
         Top             =   720
         Width           =   255
         Height          =   4900
         TabStop         =   0
         Visible         =   0
      End
   End
   Begin VB.PictureBox paneToolbox
      Left            =   2310
      Top             =   1785
      Width           =   1350
      Height          =   5940
      BorderStyle     =   0
      TabStop         =   0
      Begin VB.PictureBox gripToolbox
         Left            =   0
         Top             =   0
         Width           =   1350
         Height          =   300
         BorderStyle     =   0
         BackColor       =   &H00E4DDD1&
         AutoRedraw      =   -1
         TabStop         =   0
      End
      Begin VB.PictureBox picToolbox
         Left            =   0
         Top             =   330
         Width           =   1350
         Height          =   5600
         TabIndex        =   11
         BorderStyle     =   0
         ScaleMode       =   3
         AutoRedraw      =   -1
      End
      Begin VB.VScrollBar vsbToolbox
         Left            =   1095
         Top             =   330
         Width           =   255
         Height          =   5600
         TabStop         =   0
         Visible         =   0
      End
   End
   Begin VB.PictureBox paneWatch
      Left            =   10560
      Top             =   1785
      Width           =   3000
      Height          =   5940
      BorderStyle     =   0
      TabStop         =   0
      Visible         =   0
      Begin VB.PictureBox gripWatch
         Left            =   0
         Top             =   0
         Width           =   3000
         Height          =   300
         BorderStyle     =   0
         BackColor       =   &H00E4DDD1&
         AutoRedraw      =   -1
         TabStop         =   0
      End
      Begin MSComctlLib.ListView lvwWatch
         Left            =   0
         Top             =   360
         Width           =   3000
         Height          =   4700
         TabIndex        =   41
         View            =   3
         LabelEdit       =   1
         HideSelection   =   0
         FullRowSelect   =   -1
         GridLines       =   -1
      End
      Begin VB.TextBox txtWatch
         Left            =   0
         Top             =   5160
         Width           =   3000
         Height          =   330
         TabIndex        =   42
         ToolTipText     =   "Expression to watch: type one and press Enter"
      End
      Begin VB.CommandButton cmdWatchAdd
         Left            =   0
         Top             =   5580
         Width           =   900
         Height          =   330
         TabIndex        =   43
         Caption         =   "Add"
      End
      Begin VB.CommandButton cmdWatchEdit
         Left            =   960
         Top             =   5580
         Width           =   900
         Height          =   330
         TabIndex        =   44
         Caption         =   "Edit"
      End
      Begin VB.CommandButton cmdWatchRemove
         Left            =   1920
         Top             =   5580
         Width           =   900
         Height          =   330
         TabIndex        =   45
         Caption         =   "Remove"
      End
   End
   Begin VB.PictureBox paneProblems
      BorderStyle     =   0
      Height          =   3000
      Left            =   0
      TabIndex        =   300
      TabStop         =   0
      Top             =   0
      Visible         =   0
      Width           =   3000
      Begin VB.PictureBox gripProblems
         BackColor       =   &H00E4DDD1&
         AutoRedraw      =   -1
         BorderStyle     =   0
         Height          =   300
         Left            =   0
         TabIndex        =   301
         TabStop         =   0
         Top             =   0
         Width           =   3000
      End
      Begin MSComctlLib.ListView lvwProblems
         Height          =   1500
         Left            =   0
         TabIndex        =   302
         Top             =   330
         Width           =   3000
         View            =   3
         LabelEdit       =   1
         HideSelection   =   0
         FullRowSelect   =   -1
      End
   End
   Begin VB.PictureBox paneGit
      BorderStyle     =   0
      Height          =   3000
      Left            =   0
      TabIndex        =   310
      TabStop         =   0
      Top             =   0
      Visible         =   0
      Width           =   3000
      Begin VB.PictureBox gripGit
         BackColor       =   &H00E4DDD1&
         AutoRedraw      =   -1
         BorderStyle     =   0
         Height          =   300
         Left            =   0
         TabIndex        =   311
         TabStop         =   0
         Top             =   0
         Width           =   3000
      End
      Begin VB.ComboBox cboGitBranch
         Height          =   315
         Left            =   0
         Style           =   2
         TabIndex        =   312
         ToolTipText     =   "The branch; choose another one to go to it"
         Top             =   345
         Width           =   2400
      End
      Begin VB.CommandButton cmdGitMore
         Caption         =   "..."
         Height          =   315
         Left            =   0
         TabIndex        =   313
         ToolTipText     =   "More Git commands"
         Top             =   0
         Width           =   900
      End
      Begin MSComctlLib.ListView lvwGit
         Height          =   1500
         Left            =   0
         TabIndex        =   314
         Top             =   720
         Width           =   3000
         View            =   3
         LabelEdit       =   1
         HideSelection   =   0
         FullRowSelect   =   -1
      End
      Begin VB.CommandButton cmdGitStage
         Caption         =   "Stage"
         Height          =   315
         Left            =   0
         TabIndex        =   315
         ToolTipText     =   "Take the selected file into the next commit"
         Top             =   0
         Width           =   900
      End
      Begin VB.CommandButton cmdGitUnstage
         Caption         =   "Unstage"
         Height          =   315
         Left            =   0
         TabIndex        =   316
         ToolTipText     =   "Leave the selected file out of the next commit"
         Top             =   0
         Width           =   900
      End
      Begin VB.CommandButton cmdGitDiff
         Caption         =   "Changes"
         Height          =   315
         Left            =   0
         TabIndex        =   317
         ToolTipText     =   "Show what changed in the selected file"
         Top             =   0
         Width           =   900
      End
      Begin VB.TextBox txtGitMessage
         Height          =   720
         Left            =   0
         MultiLine       =   -1
         ScrollBars      =   2
         TabIndex        =   318
         ToolTipText     =   "What the commit is about"
         Top             =   0
         Width           =   3000
      End
      Begin VB.CommandButton cmdGitCommit
         Caption         =   "Commit"
         Height          =   315
         Left            =   0
         TabIndex        =   319
         ToolTipText     =   "Commit the staged files"
         Top             =   0
         Width           =   900
      End
      Begin VB.CommandButton cmdGitPush
         Caption         =   "Push"
         Height          =   315
         Left            =   0
         TabIndex        =   320
         ToolTipText     =   "Send the commits to the remote"
         Top             =   0
         Width           =   900
      End
   End
   Begin VB.PictureBox paneConsole
      Left            =   120
      Top             =   7875
      Width           =   12930
      Height          =   1470
      BorderStyle     =   0
      TabStop         =   0
      Begin VB.PictureBox gripConsole
         Left            =   0
         Top             =   0
         Width           =   12930
         Height          =   300
         BorderStyle     =   0
         BackColor       =   &H00E4DDD1&
         AutoRedraw      =   -1
         TabStop         =   0
      End
      Begin MSComctlLib.TabStrip tabConsole
         Left            =   0
         Top             =   330
         Width           =   12000
         Height          =   360
         TabIndex        =   46
         _Version        =   393216
      End
      Begin VB.CommandButton cmdShellNew
         Caption         =   "+"
         Left            =   12060
         Top             =   345
         Width           =   360
         Height          =   300
         TabIndex        =   47
         ToolTipText     =   "New shell tab"
      End
      Begin VB.CommandButton cmdShellClose
         Caption         =   "x"
         Left            =   12450
         Top             =   345
         Width           =   360
         Height          =   300
         TabIndex        =   48
         ToolTipText     =   "Close this shell tab"
      End
      Begin VB.PictureBox picShell
         Left            =   0
         Top             =   720
         Width           =   12600
         Height          =   700
         BorderStyle     =   0
         BackColor       =   &H003F3328&
         ScaleMode       =   3
         AutoRedraw      =   -1
         TabIndex        =   49
         Visible         =   0
      End
      Begin VB.VScrollBar vsbShell
         Left            =   12600
         Top             =   720
         Width           =   255
         Height          =   700
         TabStop         =   0
         Visible         =   0
      End
      Begin VB.TextBox txtConsole
         Left            =   0
         Top             =   360
         Width           =   12930
         Height          =   1100
         Locked          =   -1
         MultiLine       =   -1
         ScrollBars      =   2
         BackColor       =   &H003F3328&
         ForeColor       =   &H00F7F5F1&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
         EndProperty
      End
      Begin VB.TextBox txtCommand
         Left            =   0
         Top             =   1140
         Width           =   12930
         Height          =   315
         TabIndex        =   40
         ToolTipText     =   "Debugger command (print, info locals, backtrace...)"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
         EndProperty
      End
   End
   Begin VB.PictureBox picMargin
      Index           =   0
      BeginProperty Font
         Name            =   "Consolas"
         Size            =   10
         Weight          =   400
      EndProperty
      Left            =   2310
      Top             =   1785
      Width           =   600
      Height          =   5940
      BorderStyle     =   0
      BackColor       =   &H00F3F3F3&
      ForeColor       =   &H00807365&
      ScaleMode       =   3
      AutoRedraw      =   -1
      TabStop         =   0
      Visible         =   0
      ToolTipText     =   "Double-click a line number to set or clear a breakpoint"
   End
   Begin VB.TextBox txtSource
      Index           =   0
      BeginProperty Font
         Name            =   "Consolas"
         Size            =   10
         Weight          =   400
      EndProperty
      Left            =   2310
      Top             =   1785
      Width           =   10740
      Height          =   5940
      TabIndex        =   15
      BackColor       =   &H80000005&
      MultiLine       =   -1
      ScrollBars      =   3
      Visible         =   0   'False
   End
   Begin VB.PictureBox picLayout
      Index           =   0
      Left            =   2310
      Top             =   1785
      Width           =   8130
      Height          =   5940
      TabIndex        =   16
      BackColor       =   &H00F3F3F3&
      AutoRedraw      =   -1
      Visible         =   0   'False
   End
   Begin MSComctlLib.StatusBar stsEditor
      Left            =   0
      Top             =   10020
      Width           =   13200
      Height          =   330
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628}
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628}
            Object.Width    =   11850
            Key             =   "message"
            Text            =   "Open a project, form, or module."
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628}
            Object.Width    =   1350
            Key             =   "mode"
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuFile
      Caption         =   "&File"
      Begin VB.Menu mnuNewProject
         Caption         =   "New &Project..."
      End
      Begin VB.Menu mnuNewForm
         Caption         =   "&New Form..."
      End
      Begin VB.Menu mnuOpen
         Caption         =   "&Open..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuSave
         Caption         =   "&Save"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuSaveAll
         Caption         =   "Save A&ll"
         Shortcut        =   ^+S
      End
      Begin VB.Menu mnuClose
         Caption         =   "&Close"
         Shortcut        =   ^{F4}
      End
      Begin VB.Menu mnuFileSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuEdit
      Caption         =   "&Edit"
      Begin VB.Menu mnuUndo
         Caption         =   "&Undo Layout"
      End
      Begin VB.Menu mnuDelete
         Caption         =   "&Delete Control"
      End
   End
   Begin VB.Menu mnuView
      Caption         =   "&View"
      Begin VB.Menu mnuDesign
         Caption         =   "&Design"
      End
      Begin VB.Menu mnuSource
         Caption         =   "&Source"
      End
      Begin VB.Menu mnuViewSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuToolsPane
         Caption         =   "&Toolbar"
      End
      Begin VB.Menu mnuFilesPane
         Caption         =   "&Project Files"
      End
      Begin VB.Menu mnuToolboxPane
         Caption         =   "Toolbo&x"
      End
      Begin VB.Menu mnuPropertiesPane
         Caption         =   "P&roperties"
      End
      Begin VB.Menu mnuConsolePane
         Caption         =   "&Console"
      End
      Begin VB.Menu mnuWatchPane
         Caption         =   "&Watches"
      End
      Begin VB.Menu mnuProblemsPane
         Caption         =   "Proble&ms"
      End
      Begin VB.Menu mnuGitPane
         Caption         =   "Source Co&ntrol"
      End
      Begin VB.Menu mnuCollapse
         Caption         =   "C&ollapse Side"
         Begin VB.Menu mnuCollapseSide
            Caption         =   "&Left"
            Index           =   0
         End
         Begin VB.Menu mnuCollapseSide
            Caption         =   "&Right"
            Index           =   1
         End
         Begin VB.Menu mnuCollapseSide
            Caption         =   "&Bottom"
            Index           =   2
         End
         Begin VB.Menu mnuCollapseSide
            Caption         =   "&Top"
            Index           =   3
         End
      End
      Begin VB.Menu mnuResetLayout
         Caption         =   "R&eset Layout"
      End
      Begin VB.Menu mnuLayoutSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuLineNumbers
         Caption         =   "&Line Numbers"
      End
      Begin VB.Menu mnuSyntaxColors
         Caption         =   "S&yntax Colors"
      End
      Begin VB.Menu mnuShellSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuShells
         Caption         =   "New S&hell Tab"
         Begin VB.Menu mnuShell
            Caption         =   "Command Prompt"
            Index           =   0
         End
      End
      Begin VB.Menu mnuShellClose
         Caption         =   "Close Shell Ta&b"
      End
   End
   Begin VB.Menu mnuProject
      Caption         =   "&Project"
      Begin VB.Menu mnuAddFile
         Caption         =   "&Add File..."
      End
      Begin VB.Menu mnuRemoveFile
         Caption         =   "&Remove File..."
      End
      Begin VB.Menu mnuBinary
         Caption         =   "&Binary Data..."
      End
      Begin VB.Menu mnuComponentSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuComponents
         Caption         =   "&Components..."
         Shortcut        =   ^T
      End
      Begin VB.Menu mnuReferences
         Caption         =   "R&eferences..."
      End
      Begin VB.Menu mnuPropertySeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuProjectProperties
         Caption         =   "&Properties..."
      End
   End
   Begin VB.Menu mnuRunMenu
      Caption         =   "Ru&n"
      Begin VB.Menu mnuRun
         Caption         =   "&Run"
         Shortcut        =   ^{F5}
      End
      Begin VB.Menu mnuBuild
         Caption         =   "&Build..."
      End
      Begin VB.Menu mnuEnd
         Caption         =   "&End"
      End
   End
   Begin VB.Menu mnuDebugMenu
      Caption         =   "&Debug"
      Begin VB.Menu mnuDebug
         Caption         =   "&Start"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuDebugEnd
         Caption         =   "&End"
      End
      Begin VB.Menu mnuDebugSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuStepInto
         Caption         =   "Step &Into"
         Shortcut        =   {F8}
      End
      Begin VB.Menu mnuStepOver
         Caption         =   "Step &Over"
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuStepOut
         Caption         =   "Step O&ut"
         Shortcut        =   ^+{F8}
      End
      Begin VB.Menu mnuRunToCursor
         Caption         =   "&Run To Cursor"
         Shortcut        =   ^{F8}
      End
      Begin VB.Menu mnuWatchSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuAddWatch
         Caption         =   "&Add Watch..."
      End
      Begin VB.Menu mnuEditWatch
         Caption         =   "Ed&it Watch..."
         Shortcut        =   ^W
      End
      Begin VB.Menu mnuQuickWatch
         Caption         =   "&Quick Watch"
         Shortcut        =   +{F9}
      End
      Begin VB.Menu mnuBreakSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuBreakpoint
         Caption         =   "&Toggle Breakpoint"
         Shortcut        =   {F9}
      End
      Begin VB.Menu mnuClearBreakpoints
         Caption         =   "&Clear All Breakpoints"
         Shortcut        =   ^+{F9}
      End
      Begin VB.Menu mnuNextSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuShowNext
         Caption         =   "Show Ne&xt Statement"
      End
      Begin VB.Menu mnuRemoteSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuRemote
         Caption         =   "On Another &Machine..."
      End
   End
   Begin VB.Menu mnuTools
      Caption         =   "&Tools"
      Begin VB.Menu mnuCheckCode
         Caption         =   "&Check Code"
      End
      Begin VB.Menu mnuUseGit
         Caption         =   "Use &Git"
      End
      Begin VB.Menu mnuToolsSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuOptions
         Caption         =   "&Options..."
      End
   End
   Begin VB.Menu mnuWindow
      Caption         =   "&Window"
      Begin VB.Menu mnuNewWindow
         Caption         =   "&New Window"
      End
      Begin VB.Menu mnuNextDocument
         Caption         =   "Ne&xt File"
         Shortcut        =   ^{F6}
      End
      Begin VB.Menu mnuCloseAll
         Caption         =   "&Close All Files"
      End
      Begin VB.Menu mnuDocumentSeparator
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuDocument
         Caption         =   ""
         Index           =   0
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuGit
      Caption         =   "Git"
      Visible         =   0   'False
      Begin VB.Menu mnuGitRefresh
         Caption         =   "&Refresh"
      End
      Begin VB.Menu mnuGitStageAll
         Caption         =   "Stage &All"
      End
      Begin VB.Menu mnuGitDiscard
         Caption         =   "&Discard Changes..."
      End
      Begin VB.Menu mnuGitSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuGitFetch
         Caption         =   "&Fetch"
      End
      Begin VB.Menu mnuGitPull
         Caption         =   "P&ull"
      End
      Begin VB.Menu mnuGitPush
         Caption         =   "&Push"
      End
      Begin VB.Menu mnuGitSeparator2
         Caption         =   "-"
      End
      Begin VB.Menu mnuGitBranch
         Caption         =   "New &Branch..."
      End
      Begin VB.Menu mnuGitHistory
         Caption         =   "&History"
      End
      Begin VB.Menu mnuGitFileHistory
         Caption         =   "History of the &File"
      End
      Begin VB.Menu mnuGitSeparator3
         Caption         =   "-"
      End
      Begin VB.Menu mnuGitCreate
         Caption         =   "&Create Repository"
      End
   End
   Begin VB.Menu mnuTree
      Caption         =   "Project file"
      Visible         =   0   'False
      Begin VB.Menu mnuTreeOpen
         Caption         =   "&Open"
      End
      Begin VB.Menu mnuTreeCode
         Caption         =   "View &Code"
      End
      Begin VB.Menu mnuTreeObject
         Caption         =   "View O&bject"
      End
      Begin VB.Menu mnuTreeBinary
         Caption         =   "&Binary Data..."
      End
      Begin VB.Menu mnuTreeSeparator
         Caption         =   "-"
      End
      Begin VB.Menu mnuTreeAdd
         Caption         =   "&Add File..."
      End
      Begin VB.Menu mnuTreeRemove
         Caption         =   "&Remove File..."
      End
   End
End
Attribute VB_Name = "frmEditor"
Attribute VB_PredeclaredId = True
Option Explicit

Private workspacePath As String
Private runTarget As String
Private activePath As String
Private files() As String
Private fileCount As Long
Private savedText As String
Private documentText As String
Private sourceShown As String
Private designing As Boolean
Private settingLists As Boolean
Private undoLists() As Collection   ' of each file: its layouts before the changes
Private scaleFactor As Double
Private picked As Long
Private dragging As Boolean
Private startX As Single
Private startY As Single
' Where the form's client area is in the design view, and how the pointer
' resizes the form: 1 its right edge, 2 its bottom edge, 3 both.
Private clientX As Double
Private clientY As Double
Private frameEndX As Double
Private frameEndY As Double
Private resizing As Long
Private outlineX As Single
Private outlineY As Single
Private menuToOpen As Long
Private Const Margin As Long = 210
Private WithEvents toolBar As WfcCommandBar
Private WithEvents docks As WfcDockHost
Private WithEvents grid As WfcPropertyGrid
Private WithEvents palette As WfcToolPalette
' The controls of the toolbox: the class, the Object= value of its library and
' the file that describes it ("" where there is none).
Private Type ToolPart
    Kind As String
    Library As String
    Source As String
End Type
Private parts() As ToolPart
Private partCount As Long
Private tool As String              ' the class to draw, or ""
Private drawing As Boolean          ' the outline of a new control
Private panelsX As Long             ' the area of the panels
Private panelsY As Long
Private panelsW As Long
Private panelsH As Long
Private editorConsole As WfcConsole
Private shells() As WfcTerminal
Private openShells As Long
Private frontShell As Long          ' in `shells`; -1 for the Output tab
Private settingShells As Boolean
Private panesReady As Boolean
Private baseCaption As String
Private toolMode As String
Private toolLog As String
Private toolOffset As Long
Private toolProcess As Long
Private toolId As Long
Private toolPipe As Long
Private toolStopping As Boolean
Private buildOutput As String
Private buildWarned As Boolean
Private debugPaused As Boolean
Private debugTail As String
Private debugQueue As String
Private debugFile As String
Private debugLine As Long
Private runToLine As String
Private watchSerial As Long
Private watchEditing As String
Private heldReply As String
Private quickWatch As String
Private lineNumbers As Boolean
Private syntaxColors As Boolean
Private codeViews() As WfcCodeView  ' of each file, by the same index
Private marginShown As String
Private checkCode As Boolean        ' the linter looks at the source
Private lintQueue As String         ' files to look at, each ended by vbLf
Private git As WfcGit
Private gitTask As String           ' what git does in the background
Private settingGit As Boolean
Private marginLine As Long
Private sourceKnown As String
Private showingSource As Boolean

' What the editor keeps of each open file. Each has its own controls, by the
' same index, in a panel of `docks`. The variables above, and these three
' boxes, are those of the file in use: `UseDocument` changes places.
Private Type DocumentInfo
    Path As String                  ' "" when the place is free
    Saved As String
    Content As String
    Shown As String
    Designing As Boolean
    Picked As Long
    Known As String
    Margin As String
End Type
Private documents() As DocumentInfo
Private documentCount As Long       ' places, free ones too
Private current As Long             ' 0 when no file is open
Private sourceBox As TextBox
Private marginBox As PictureBox
Private layoutBox As PictureBox
Private itemsOf As Long             ' the file whose form `Items` describes
Private borrowing As Boolean        ' another file is in use for a moment
Private arrangingAll As Boolean

Private Sub Form_Load()
    Dim path As String
    ReDim documents(0 To 0)
    ReDim undoLists(0 To 0)
    Set undoLists(0) = New Collection
    Set sourceBox = txtSource(0)
    Set marginBox = picMargin(0)
    Set layoutBox = picLayout(0)
    Set toolBar = New WfcCommandBar
    Set docks = New WfcDockHost
    Set editorConsole = New WfcConsole
    docks.Attach Me, 120
    PrepareIcons
    docks.AddPanel "files", "Project files", paneFiles, gripFiles, 1500, 1500, 2700, 5400
    docks.AddPanel "toolbox", "Toolbox", paneToolbox, gripToolbox, 840, 1500, 1500, 5400
    docks.AddPanel "properties", "Properties", paneInspector, gripInspector, 1800, 1500, 3300, 6180
    docks.AddPanel "watch", "Watches", paneWatch, gripWatch, 1500, 1800, 4500, 5400
    docks.AddPanel "console", "Console", paneConsole, gripConsole, 2400, 1560, 7200, 3120
    docks.AddPanel "problems", "Problems", paneProblems, gripProblems, 1800, 1200, 7200, 3120
    docks.AddPanel "git", "Source Control", paneGit, gripGit, 2100, 3600, 3300, 6000
    docks.Places.DockSide "files", "left", 2700
    docks.Places.DockBeside "toolbox", "files", "right", 1290
    docks.Places.DockWith "git", "files"
    docks.Places.SetOpen "git", False
    docks.Places.DockSide "watch", "right", 3000
    docks.Places.DockBeside "properties", "watch", "left", 3000
    docks.Places.DockSide "console", "bottom", 1830
    docks.Places.SetOpen "watch", False
    docks.Places.DockWith "problems", "console"
    docks.Places.Activate "console"
    lvwWatch.ColumnHeaders.Add , "expression", "Expression", 1000
    lvwWatch.ColumnHeaders.Add , "value", "Value", 1150
    lvwWatch.ColumnHeaders.Add , "type", "Type", 800
    lvwProblems.ColumnHeaders.Add , "message", "Problem", 5400
    lvwProblems.ColumnHeaders.Add , "file", "File", 1800
    lvwProblems.ColumnHeaders.Add , "line", "Line", 700
    lvwProblems.ColumnHeaders.Add , "rule", "Rule", 1800
    lvwGit.ColumnHeaders.Add , "file", "File", 1500
    lvwGit.ColumnHeaders.Add , "change", "Change", 900
    lvwGit.ColumnHeaders.Add , "staged", "Staged", 690
    Set git = New WfcGit
    editorConsole.Attach txtConsole
    frontShell = -1
    PrepareShells
    editorConsole.WriteLine "WFC Editor"
    toolBar.Attach Me, picTools, "Standard"
    toolBar.AddButton "open", "Open (Ctrl+O)", "open"
    toolBar.AddButton "save", "Save (Ctrl+S)", "save"
    toolBar.AddSeparator
    toolBar.AddButton "run", "Run (Ctrl+F5)", "run"
    toolBar.AddButton "build", "Build", "build"
    toolBar.AddButton "debug", "Start (F5)", "debug"
    toolBar.AddButton "end", "End", "end"
    toolBar.AddSeparator
    toolBar.AddButton "into", "Step Into (F8)", "into"
    toolBar.AddButton "over", "Step Over (Shift+F8)", "over"
    toolBar.AddButton "out", "Step Out (Ctrl+Shift+F8)", "out"
    toolBar.AddSeparator
    toolBar.AddButton "breakpoint", "Toggle Breakpoint (F9)", "breakpoint"
    toolBar.AddButton "watch", "Watches", "watch"
    toolBar.AddSeparator
    toolBar.AddButton "design", "Design", "design"
    toolBar.AddButton "source", "Source", "source"
    toolBar.AddButton "undo", "Undo Layout", "undo"
    docks.AddBar "standard", toolBar
    Set grid = New WfcPropertyGrid
    grid.Attach picProperties, vsbProperties, txtProperty, cboProperty, cmdProperty
    Set palette = New WfcToolPalette
    palette.Attach picToolbox, vsbToolbox
    docks.KeepDefault
    Call docks.Restore(EditorSetting("View", "Layout", ""))
    lineNumbers = EditorNumber("View", "LineNumbers", 1) <> 0
    syntaxColors = EditorNumber("View", "SyntaxColors", 1) <> 0
    checkCode = EditorNumber("Lint", "Enabled", 1) <> 0
    mnuUseGit.Checked = EditorNumber("Git", "Enabled", 1) <> 0
    ShowGitChoice
    panesReady = True
    SetEditorIcon Me.hwnd
    FillParts
    WidenList cboObjects.hwnd, 220
    WidenList cboProperty.hwnd, 160
    path = Unquote(Trim$(Command$))
    ShowView False
    If Len(path) > 0 Then OpenWorkspace path
End Sub

Private Sub Form_Resize()
    ArrangeEditor
End Sub

Private Sub ArrangeEditor()
    Dim x As Long, y As Long, w As Long, h As Long
    If Not panesReady Then Exit Sub
    w = Me.ScaleWidth
    h = Me.ScaleHeight
    EditorClient Me.hwnd, w, h
    If w < 4200 Or h < 3000 Then Exit Sub
    stsEditor.Move 0, h - stsEditor.Height, w
    If w > stsEditor.Panels("mode").Width Then
        stsEditor.Panels("message").Width = w - stsEditor.Panels("mode").Width
    End If
    h = h - stsEditor.Height
    ' The toolbar takes a strip of its edge, and the panels have what is left.
    docks.ArrangeBars x, y, w, h
    panelsX = x + 120
    panelsY = y + 105
    panelsW = w - 240
    panelsH = h - 225
    arrangingAll = True
    docks.ArrangePanels panelsX, panelsY, panelsW, panelsH
    If current > 0 Then PlaceDocument current
    arrangingAll = False
    SyncWindowMenus
    If designing Then DrawLayout
End Sub

Private Sub docks_Arrange()
    ' While a splitter is dragged, only what has to follow it.
    ArrangeEditor
End Sub

Private Sub docks_Placed()
    If panesReady Then KeepEditorSetting "View", "Layout", docks.State
End Sub

Private Sub docks_ContextMenu(ByVal Key As String)
    ChoosePanes
End Sub

Private Sub docks_PanelSized(ByVal Key As String)
    Select Case Key
    Case "files": SizeFiles
    Case "properties": SizeInspector
    Case "toolbox": palette.Place 0, 330, paneToolbox.ScaleWidth, paneToolbox.ScaleHeight - 330
    Case "watch": SizeWatches
    Case "console": SizeConsole
    Case "problems": SizeProblems
    Case "git": SizeGit
    Case Else
        PlaceDocument DocumentOf(Key)
        If designing And Not arrangingAll Then DrawLayout
    End Select
End Sub

Private Sub SizeFiles()
    Dim room As Long
    room = paneFiles.ScaleHeight
    If room < 1000 Then Exit Sub
    tvwFiles.Width = paneFiles.ScaleWidth
    tvwFiles.Height = room - 760
    cmdLink.Top = room - 360
    cmdUnlink.Top = cmdLink.Top
End Sub

Private Sub SizeInspector()
    Dim width As Long
    width = paneInspector.ScaleWidth
    If width < 900 Or paneInspector.ScaleHeight < 1100 Then Exit Sub
    cboObjects.Width = width
    grid.Place 0, 720, width, paneInspector.ScaleHeight - 720
End Sub

Private Sub SizeWatches()
    Dim width As Long, room As Long
    width = paneWatch.ScaleWidth
    room = paneWatch.ScaleHeight
    If room < 1500 Or width < 900 Then Exit Sub
    lvwWatch.Width = width
    lvwWatch.Height = room - 1230
    txtWatch.Width = width
    txtWatch.Top = room - 780
    cmdWatchAdd.Top = room - 360
    cmdWatchEdit.Top = cmdWatchAdd.Top
    cmdWatchRemove.Top = cmdWatchAdd.Top
    cmdWatchAdd.Width = (width - 120) \ 3
    cmdWatchEdit.Left = cmdWatchAdd.Width + 60
    cmdWatchEdit.Width = cmdWatchAdd.Width
    cmdWatchRemove.Left = 2 * cmdWatchEdit.Left
    cmdWatchRemove.Width = cmdWatchAdd.Width
End Sub

Private Sub SizeProblems()
    Dim width As Long
    width = paneProblems.ScaleWidth
    If paneProblems.ScaleHeight < 800 Then Exit Sub
    lvwProblems.Move 0, 330, width, paneProblems.ScaleHeight - 330
    If width > 6600 Then lvwProblems.ColumnHeaders(1).Width = width - 4700
End Sub

Private Sub SizeGit()
    Dim width As Long, room As Long, part As Long
    width = paneGit.ScaleWidth
    room = paneGit.ScaleHeight
    If width < 1200 Or room < 2700 Then Exit Sub
    part = (width - 120) \ 3
    cboGitBranch.Width = width - 480
    cmdGitMore.Move width - 420, 345, 420
    lvwGit.Move 0, 720, width, room - 2310
    If width > 2500 Then lvwGit.ColumnHeaders(1).Width = width - 1920
    cmdGitStage.Move 0, room - 1530, part
    cmdGitUnstage.Move part + 60, room - 1530, part
    cmdGitDiff.Move 2 * part + 120, room - 1530, part
    txtGitMessage.Move 0, room - 1155, width, 750
    cmdGitCommit.Move 0, room - 345, 2 * part + 60
    cmdGitPush.Move 2 * part + 120, room - 345, part
End Sub

Private Sub SizeConsole()
    Dim width As Long, room As Long, y As Long
    width = paneConsole.ScaleWidth
    room = paneConsole.ScaleHeight
    If room < 1100 Or width < 1200 Then Exit Sub
    y = 360
    If tabConsole.Visible Then
        y = 720
        tabConsole.Width = width - 840
        cmdShellNew.Left = width - 780
        cmdShellClose.Left = width - 390
    End If
    txtConsole.Move 0, y, width, room - y - txtCommand.Height - 30
    txtCommand.Width = width
    txtCommand.Top = room - txtCommand.Height
    picShell.Move 0, y, width - vsbShell.Width, room - y
    vsbShell.Move width - vsbShell.Width, y, vsbShell.Width, room - y
    If frontShell >= 0 Then
        shells(frontShell).FitTo
        shells(frontShell).Repaint
        SyncShellScroll
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If toolMode = "build" Then
        EditorStatus "A build is running. Wait for it to finish before closing."
        Cancel = 1
        Exit Sub
    End If
    If git.Running Then
        EditorStatus "Git is still busy. Wait for it to finish before closing."
        Cancel = 1
        Exit Sub
    End If
    If Len(toolMode) > 0 Then EndProgram
    If Not MayCloseAll() Then
        Cancel = 1
        Exit Sub
    End If
    CloseAllShells
    If panesReady Then
        panesReady = False
        tmrLint.Enabled = False
        CloseCodeViews
        grid.Shutdown
        palette.Shutdown
        docks.Shutdown
    End If
End Sub

Private Function SideName(ByVal index As Long) As String
    SideName = Choose(index + 1, "left", "right", "bottom", "top")
End Function

Private Sub SyncWindowMenus()
    Dim i As Long, side As String
    mnuToolsPane.Checked = toolBar.Visible
    mnuFilesPane.Checked = docks.IsShown("files")
    mnuPropertiesPane.Checked = docks.IsShown("properties")
    mnuPropertiesPane.Enabled = ExtensionOf(activePath) = "frm"
    mnuToolboxPane.Checked = docks.IsShown("toolbox")
    mnuToolboxPane.Enabled = mnuPropertiesPane.Enabled
    mnuConsolePane.Checked = docks.IsShown("console")
    mnuWatchPane.Checked = docks.IsShown("watch")
    mnuProblemsPane.Checked = docks.IsShown("problems")
    mnuGitPane.Checked = docks.IsShown("git")
    For i = 0 To 3
        side = SideName(i)
        mnuCollapseSide(i).Checked = docks.IsCollapsed(side)
        mnuCollapseSide(i).Enabled = docks.HasSide(side)
    Next i
End Sub

Private Sub TogglePane(ByVal id As Long)
    Select Case id
    Case 1: toolBar.SetOpen Not toolBar.Visible
    Case 2: docks.SetOpen "files", Not docks.IsShown("files")
    Case 3: ToggleDesignPane "properties"
    Case 8: ToggleDesignPane "toolbox"
    Case 4: docks.SetOpen "console", Not docks.IsShown("console")
    Case 5: docks.SetOpen "watch", Not docks.IsShown("watch")
    Case 6: docks.SetOpen "problems", Not docks.IsShown("problems")
    Case 7
        If Not mnuGitPane.Enabled Then Exit Sub
        docks.SetOpen "git", Not docks.IsShown("git")
        If docks.IsShown("git") Then RefreshGit
    End Select
End Sub

' A panel that is there in Design view only.
Private Sub ToggleDesignPane(ByVal key As String)
    If ExtensionOf(activePath) <> "frm" Then Exit Sub
    If Not designing Then
        SyncSource
        docks.SetOpen key, True
        ShowView True
    Else
        docks.SetOpen key, Not docks.IsShown(key)
    End If
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button <> 2 Or Y >= 0 Or Not panesReady Then Exit Sub
    ChoosePanes
End Sub

Private Sub ChoosePanes()
    TogglePane PaneContextMenu(Me.hwnd, toolBar.Visible, docks.IsShown("files"), _
                              docks.IsShown("properties"), docks.IsShown("console"), _
                              docks.IsShown("watch"), docks.IsShown("problems"), _
                              docks.IsShown("git"), mnuGitPane.Enabled, _
                              docks.IsShown("toolbox"))
End Sub

Private Sub mnuToolsPane_Click()
    TogglePane 1
End Sub

Private Sub mnuFilesPane_Click()
    TogglePane 2
End Sub

Private Sub mnuPropertiesPane_Click()
    TogglePane 3
End Sub

Private Sub mnuToolboxPane_Click()
    TogglePane 8
End Sub

Private Sub mnuConsolePane_Click()
    TogglePane 4
End Sub

Private Sub mnuWatchPane_Click()
    TogglePane 5
End Sub

Private Sub mnuProblemsPane_Click()
    TogglePane 6
End Sub

Private Sub mnuGitPane_Click()
    TogglePane 7
End Sub

Private Sub mnuCollapseSide_Click(Index As Integer)
    docks.SetCollapsed SideName(Index), Not docks.IsCollapsed(SideName(Index))
End Sub

Private Sub mnuResetLayout_Click()
    docks.Reset
    EditorStatus "The panels and the toolbar are at their first places again."
End Sub

Private Sub toolBar_ContextMenu()
    ChoosePanes
End Sub

Private Sub EditorStatus(ByVal text As String)
    stsEditor.Panels("message").Text = text
    If Not editorConsole Is Nothing Then editorConsole.WriteLine text
End Sub

' A hint while the user works, which the console need not keep.
Private Sub EditorTip(ByVal text As String)
    stsEditor.Panels("message").Text = text
End Sub

Private Sub SyncCommands()
    Dim i As Long
    ListOpenFiles
    mnuSave.Enabled = Len(activePath) > 0
    mnuSaveAll.Enabled = mnuSave.Enabled
    mnuClose.Enabled = mnuSave.Enabled
    mnuCloseAll.Enabled = mnuSave.Enabled
    mnuNextDocument.Enabled = NextDocument() <> current
    mnuUndo.Enabled = designing And undoLists(current).Count > 0
    mnuDelete.Enabled = designing And picked > 0
    mnuDesign.Enabled = ExtensionOf(activePath) = "frm" And Not designing
    mnuSource.Enabled = Len(activePath) > 0 And designing
    mnuDesign.Checked = designing
    mnuSource.Checked = Not designing And Len(activePath) > 0
    mnuAddFile.Enabled = cmdLink.Enabled
    mnuRemoveFile.Enabled = cmdUnlink.Enabled
    mnuComponents.Enabled = cmdLink.Enabled
    mnuReferences.Enabled = cmdLink.Enabled
    mnuProjectProperties.Enabled = cmdLink.Enabled
    mnuBinary.Enabled = Len(BinaryPath()) > 0
    mnuTreeBinary.Enabled = mnuBinary.Enabled
    mnuCheckCode.Checked = checkCode
    mnuRun.Enabled = Len(runTarget) > 0 And Len(toolMode) = 0
    mnuBuild.Enabled = mnuRun.Enabled
    mnuDebug.Enabled = mnuRun.Enabled Or debugPaused
    If debugPaused Then
        mnuDebug.Caption = "&Continue"
    Else
        mnuDebug.Caption = "&Start"
    End If
    mnuStepInto.Enabled = debugPaused
    mnuStepOver.Enabled = debugPaused
    mnuStepOut.Enabled = debugPaused
    mnuEnd.Enabled = toolMode = "run" Or toolMode = "debug"
    mnuDebugEnd.Enabled = toolMode = "debug"
    mnuBreakpoint.Enabled = Len(activePath) > 0 And Not designing
    mnuClearBreakpoints.Enabled = BreakpointCount() > 0
    mnuRunToCursor.Enabled = mnuBreakpoint.Enabled And mnuDebug.Enabled
    mnuShowNext.Enabled = debugPaused
    mnuRemote.Enabled = Len(toolMode) = 0
    mnuRemote.Checked = DebugsRemotely()
    mnuQuickWatch.Enabled = debugPaused
    SyncWatchCommands
    mnuLineNumbers.Checked = lineNumbers
    mnuSyntaxColors.Checked = syntaxColors
    ' The debugger names lines of the source it started with.
    For i = 0 To documentCount
        txtSource(i).Locked = i = 0 Or toolMode = "debug"
    Next i
    toolBar.SetEnabled "save", mnuSave.Enabled
    toolBar.SetEnabled "run", mnuRun.Enabled
    toolBar.SetEnabled "build", mnuBuild.Enabled
    toolBar.SetEnabled "debug", mnuDebug.Enabled
    toolBar.SetTip "debug", IIf(debugPaused, "Continue (F5)", "Start (F5)")
    toolBar.SetEnabled "end", mnuEnd.Enabled
    toolBar.SetEnabled "into", mnuStepInto.Enabled
    toolBar.SetEnabled "over", mnuStepOver.Enabled
    toolBar.SetEnabled "out", mnuStepOut.Enabled
    toolBar.SetEnabled "breakpoint", mnuBreakpoint.Enabled
    toolBar.SetEnabled "design", mnuDesign.Enabled
    toolBar.SetEnabled "source", mnuSource.Enabled
    toolBar.SetEnabled "undo", mnuUndo.Enabled
    ShowModeCaption
End Sub

' The title says when the program runs or is in break mode, as in VB6.
Private Sub ShowModeCaption()
    Dim text As String
    text = baseCaption
    If Len(text) = 0 Then text = "WFC Editor"
    If debugPaused Then
        text = text & " [break]"
    ElseIf toolMode = "run" Or toolMode = "debug" Then
        text = text & " [run]"
    End If
    If Me.Caption <> text Then Me.Caption = text
End Sub

Private Sub mnuOpen_Click()
    OpenFromDialog
End Sub

Private Sub mnuNewForm_Click()
    NewFormFile
End Sub

Private Sub mnuNewProject_Click()
    Dim path As String, formPath As String, name As String, startup As String
    Dim projectText As String, formText As String, disk As String
    If Not ToolIdle() Then Exit Sub
    path = PickPath("Create a Visual Basic project", "Visual Basic projects|*.vbp", _
        FolderOf(workspacePath) & "Project1.vbp", True, "vbp")
    If Len(path) = 0 Then Exit Sub
    path = FullEditorPath(path)
    If ExtensionOf(path) <> "vbp" Or FileExists(path) Then
        EditorStatus "Choose an unused .vbp file name."
        Exit Sub
    End If
    name = NewFormName(path)
    startup = name & "Form"
    formPath = FolderOf(path) & startup & ".frm"
    If FileExists(formPath) Then
        EditorStatus FileTitle(formPath) & " already exists. Choose a different project name."
        Exit Sub
    End If
    If Not MayCloseAll() Then Exit Sub
    formText = StarterForm(startup)
    projectText = "Type=Exe" & vbCrLf & "Form=" & FileTitle(formPath) & vbCrLf & _
        "Startup=" & Arg(startup) & vbCrLf & "Name=" & Arg(name) & vbCrLf
    If Not CreateEditorFile(formPath, formText) Then
        EditorStatus "Could not create " & FileTitle(formPath) & "."
        Exit Sub
    End If
    If Not CreateEditorFile(path, projectText) Then
        On Error Resume Next
        If ReadFileText(formPath, disk) Then
            If disk = formText Then Kill formPath
        End If
        On Error GoTo 0
        EditorStatus "Could not create " & FileTitle(path) & "."
        Exit Sub
    End If
    CloseAll
    SetWorkspace path
    LoadDocument formPath
    EditorStatus "Created " & FileTitle(path) & " and " & FileTitle(formPath) & "."
End Sub

Private Sub mnuNewWindow_Click()
    Dim executable As String, arguments As String, result As Long
    executable = EditorExecutable()
    If Len(workspacePath) > 0 Then arguments = Arg(workspacePath)
    If LCase$(FileTitle(executable)) = "wfc.exe" Then
        arguments = Arg(App.Path & "\wfceditor.vbp") & " -- " & arguments
    End If
    result = LaunchEditorProgram(Me.hwnd, executable, arguments, "")
    If result > 32 Then
        EditorStatus "Opened a new editor window."
    Else
        EditorStatus "Could not open another editor window (Windows error " & _
                     CStr(result) & ")."
    End If
End Sub

Private Sub mnuSave_Click()
    SaveActiveFile
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuUndo_Click()
    Dim before As String, count As Long
    count = undoLists(current).Count
    If Not designing Or count = 0 Then Exit Sub
    before = undoLists(current)(count)
    undoLists(current).Remove count
    FollowDocument documentText, before
    documentText = before
    ShowView True
End Sub

Private Sub ForgetUndo()
    Set undoLists(current) = New Collection
End Sub

Private Sub mnuDelete_Click()
    If Not designing Or picked < 1 Or picked >= ItemCount Then Exit Sub
    EraseItem
End Sub

Private Sub mnuDesign_Click()
    If current = 0 Or ExtensionOf(activePath) <> "frm" Then Exit Sub
    SyncSource
    ShowView True
End Sub

Private Sub mnuSource_Click()
    ShowView False
End Sub

Private Sub mnuAddFile_Click()
    cmdLink_Click
End Sub

Private Sub mnuRemoveFile_Click()
    cmdUnlink_Click
End Sub

Private Sub mnuRun_Click()
    RunProject
End Sub

Private Sub mnuBuild_Click()
    BuildProject
End Sub

Private Sub mnuDebug_Click()
    DebugProject
End Sub

Private Sub toolBar_ButtonClick(ByVal Key As String)
    Select Case Key
    Case "open": OpenFromDialog
    Case "save": SaveActiveFile
    Case "run": RunProject
    Case "build": BuildProject
    Case "debug": DebugProject
    Case "end": EndProgram
    Case "into": mnuStepInto_Click
    Case "over": mnuStepOver_Click
    Case "out": mnuStepOut_Click
    Case "breakpoint": ToggleBreakpoint
    Case "watch": TogglePane 5
    Case "design": mnuDesign_Click
    Case "source": mnuSource_Click
    Case "undo": mnuUndo_Click
    End Select
End Sub

Public Function PickPath(ByVal title As String, ByVal filter As String, _
                          ByVal current As String, ByVal saveAs As Boolean, _
                          Optional ByVal suffix As String = "exe") As String
    ' (The tests have no user to choose a file.)
    PickPath = EditorSetting("Test", "Pick", "")
    If Len(PickPath) > 0 Then Exit Function
    On Error GoTo Cancelled
    dlgFile.CancelError = True
    dlgFile.DialogTitle = title
    dlgFile.Filter = filter
    dlgFile.FilterIndex = 1
    dlgFile.FileName = current
    If saveAs Then
        dlgFile.DefaultExt = suffix
        dlgFile.Flags = 10
        dlgFile.ShowSave
    Else
        dlgFile.Flags = 4104
        dlgFile.ShowOpen
    End If
    PickPath = dlgFile.FileName
Cancelled:
End Function

Private Sub OpenFromDialog()
    Dim path As String, i As Long
    path = PickPath("Open Visual Basic file", _
        "Visual Basic files|*.vbp;*.frm;*.bas;*.cls;*.ctl;*.frx;*.ctx;*.res|All files|*.*", _
        workspacePath, False)
    If Len(path) = 0 Then Exit Sub
    path = FullEditorPath(path)
    If IsBinary(path) Then ShowBinary path: Exit Sub
    For i = 0 To fileCount - 1
        If LCase$(files(i)) = LCase$(path) Then
            LoadDocument files(i)
            Exit Sub
        End If
    Next i
    ' A file beside the open project's own opens in a tab of its own.
    If ExtensionOf(workspacePath) = "vbp" And ExtensionOf(path) <> "vbp" Then
        LoadDocument path
    Else
        OpenWorkspace path
    End If
End Sub

Private Function NewFormName(ByVal path As String) As String
    Dim name As String, letter As String, i As Long
    name = FileTitle(path)
    name = Left$(name, Len(name) - 4)
    For i = 1 To Len(name)
        letter = Mid$(name, i, 1)
        If letter Like "[A-Za-z0-9_]" Then
            NewFormName = NewFormName & letter
        Else
            NewFormName = NewFormName & "_"
        End If
    Next i
    If Not Left$(NewFormName, 1) Like "[A-Za-z]" Then
        NewFormName = "Form" & NewFormName
    End If
    NewFormName = Left$(NewFormName, 40)
End Function

Private Function StarterForm(ByVal name As String) As String
    StarterForm = "VERSION 5.00" & vbCrLf & "Begin VB.Form " & name & vbCrLf & _
        "   Caption         =   " & Arg(name) & vbCrLf & _
        "   ClientHeight    =   3600" & vbCrLf & _
        "   ClientWidth     =   4800" & vbCrLf & "End" & vbCrLf & _
        "Attribute VB_Name = " & Arg(name) & vbCrLf & _
        "Attribute VB_PredeclaredId = True" & vbCrLf & "Option Explicit" & vbCrLf
End Function

Private Sub NewFormFile()
    Dim path As String, text As String, name As String
    Dim problem As String, detail As String
    path = PickPath("Create a Visual Basic form", "Visual Basic forms|*.frm", _
        FolderOf(workspacePath) & "Form1.frm", True, "frm")
    If Len(path) = 0 Then Exit Sub
    If ExtensionOf(path) <> "frm" Or FileExists(path) Then
        EditorStatus "Choose an unused .frm file name."
        Exit Sub
    End If
    If Not SaveProjectFile() Then Exit Sub
    path = FullEditorPath(path)
    name = NewFormName(path)
    text = StarterForm(name)
    If Not CreateEditorFile(path, text) Then
        EditorStatus "Could not create " & FileTitle(path) & "."
        Exit Sub
    End If
    If ExtensionOf(workspacePath) = "vbp" Then
        problem = AddMember(workspacePath, path, detail)
        ReloadProjectFile
        LoadFileList
        LoadDocument path
        If Len(problem) > 0 Then
            EditorStatus "Created form. Could not add it to the project: " & problem
        Else
            EditorStatus "Created " & FileTitle(path) & " in the project."
        End If
    Else
        workspacePath = path
        runTarget = ""
        LoadFileList
        LoadDocument path
    End If
End Sub

Private Function IsSource(ByVal path As String) As Boolean
    Select Case ExtensionOf(path)
    Case "vbp", "frm", "bas", "cls", "ctl", "pag", "dsr", "dob", "txt"
        IsSource = True
    End Select
End Function

' Opening another project while the program runs would leave it running
' without an End: VB6 asks to end it first.
Private Function ToolIdle() As Boolean
    ToolIdle = Len(toolMode) = 0
    If Not ToolIdle Then EditorStatus "End the program or wait for the build first."
End Function

Private Sub OpenWorkspace(ByVal path As String)
    If Not ToolIdle() Then Exit Sub
    If Not IsSource(path) Or Not FileExists(path) Then
        EditorStatus "Choose a readable Visual Basic project or source file."
        Exit Sub
    End If
    If Not MayCloseAll() Then Exit Sub
    CloseAll
    SetWorkspace path
    If ExtensionOf(path) = "vbp" Then
        SelectFileInList
        EditorStatus "Opened " & FileTitle(path) & ". Double-click a file to edit it."
        ShowView False
    Else
        LoadDocument workspacePath
    End If
End Sub

Private Sub SetWorkspace(ByVal path As String)
    workspacePath = FullEditorPath(path)
    runTarget = ""
    If ExtensionOf(path) = "vbp" Or ExtensionOf(path) = "bas" Then
        runTarget = workspacePath
    End If
    tvwFiles.ToolTipText = workspacePath
    docks.SetTip "files", workspacePath
    LoadFileList
    FillParts
    ForgetProblems
    ShowProblems
    LintProject
    Call git.OpenFolder(FolderOf(workspacePath))
    If docks.IsShown("git") Then RefreshGit
End Sub

Private Sub AddFileToList(ByVal path As String, ByVal kind As String, ByVal name As String)
    Dim i As Long, folder As String, label As String, icon As String, item As Node
    path = FullEditorPath(path)
    For i = 0 To fileCount - 1
        If LCase$(files(i)) = LCase$(path) Then Exit Sub
    Next i
    ReDim Preserve files(0 To fileCount)
    files(fileCount) = path
    If Len(name) = 0 Then name = ObjectName(path)
    label = FileTitle(path)
    If Len(name) > 0 And LCase$(name) <> LCase$(label) Then label = name & " (" & label & ")"
    icon = IIf(kind = "form", "form", IIf(FileExists(path), "file", "missing"))
    If fileCount = 0 Then
        If ExtensionOf(path) = "vbp" Then icon = "project"
        Set item = tvwFiles.Nodes.Add(, , "f0", label, icon)
        item.Bold = icon = "project"
        item.Expanded = True
    Else
        folder = "k" & FolderName(kind)
        Set item = tvwFiles.Nodes.Add(folder, tvwChild, "f" & CStr(fileCount), label, icon)
    End If
    fileCount = fileCount + 1
End Sub

' The folders of the project tree, as in VB6's Project Explorer.
Private Function FolderName(ByVal kind As String) As String
    Select Case kind
    Case "form": FolderName = "Forms"
    Case "module": FolderName = "Modules"
    Case "class": FolderName = "Class Modules"
    Case "user control": FolderName = "User Controls"
    Case "property page": FolderName = "Property Pages"
    Case "user document": FolderName = "User Documents"
    Case "designer": FolderName = "Designers"
    Case Else: FolderName = "Related Documents"
    End Select
End Function

' The name an object of a source file has in the program.
Private Function ObjectName(ByVal path As String) As String
    Dim text As String, at As Long, last As Long
    Const Mark As String = "Attribute VB_Name = """
    Select Case ExtensionOf(path)
    Case "frm", "bas", "cls", "ctl", "pag", "dob", "dsr"
    Case Else: Exit Function
    End Select
    If Not FileExists(path) Then Exit Function
    If Not ReadFileText(path, text) Then Exit Function
    at = InStr(text, Mark)
    If at = 0 Then Exit Function
    at = at + Len(Mark)
    last = InStr(at, text, """")
    If last > at Then ObjectName = Mid$(text, at, last - at)
End Function

' The project's files under their folders. `files` has them in the order of the
' project file, the project itself first.
Private Sub LoadFileList()
    Dim entries() As KeyEntry, n As Long, i As Long, path As String
    Dim kind As String, projectName As String, folder As Variant, name As String
    settingLists = True
    tvwFiles.Nodes.Clear
    fileCount = 0
    If ExtensionOf(workspacePath) = "vbp" Then
        projectName = FileTitle(workspacePath)
        n = ReadKeyFile(workspacePath, entries)
        For i = 0 To n - 1
            If LCase$(entries(i).Key) = "name" And Len(Unquote(entries(i).Value)) > 0 Then
                projectName = Unquote(entries(i).Value)
            End If
        Next i
    End If
    AddFileToList workspacePath, "", projectName
    For Each folder In Array("Forms", "Modules", "Class Modules", "User Controls", _
                             "Property Pages", "User Documents", "Designers", _
                             "Related Documents")
        For i = 0 To n - 1
            kind = MemberKind(entries(i).Key)
            If Len(kind) > 0 And FolderName(kind) = folder Then
                tvwFiles.Nodes.Add "f0", tvwChild, "k" & folder, folder, "folder"
                Exit For
            End If
        Next i
    Next folder
    For i = 0 To n - 1
        kind = MemberKind(entries(i).Key)
        If Len(kind) > 0 Then
            path = MemberFile(entries(i).Value)
            name = ""
            If path <> entries(i).Value And InStr(entries(i).Value, ";") > 0 Then
                name = Trim$(Left$(entries(i).Value, InStr(entries(i).Value, ";") - 1))
            End If
            AddFileToList ResolvePath(FolderOf(workspacePath), Unquote(path)), kind, name
        End If
    Next i
    For i = 1 To tvwFiles.Nodes.Count
        If Left$(tvwFiles.Nodes(i).Key, 1) = "k" Then
            tvwFiles.Nodes(i).Sorted = True
            tvwFiles.Nodes(i).Expanded = True
        End If
    Next i
    tvwFiles.Tag = TreeInWords()
    baseCaption = "WFC Editor"
    If Len(projectName) > 0 Then baseCaption = projectName & " - " & baseCaption
    ShowModeCaption
    settingLists = False
End Sub

' What the tree shows, for the tests: the project, then each folder's files.
Private Function TreeInWords() As String
    Dim item As Node, text As String, i As Long
    For i = 1 To tvwFiles.Nodes.Count
        If Left$(tvwFiles.Nodes(i).Key, 1) = "k" Or i = 1 Then
            text = text & IIf(i = 1, "", " | ") & tvwFiles.Nodes(i).Text
            Set item = tvwFiles.Nodes(i).Child
            If i = 1 Then Set item = Nothing
            Do Until item Is Nothing
                text = text & IIf(item.Previous Is Nothing, ": ", ", ") & item.Text
                Set item = item.Next
            Loop
        End If
    Next i
    TreeInWords = text
End Function

' The tree's pictures: icons of Windows, on its background.
Private Sub PrepareIcons()
    Dim name As Variant
    For Each name In Array("project", "folder", "form", "file", "missing")
        picIcon.Cls
        DrawCommandIcon picIcon, CStr(name), 0, 0, 16, True
        imlFiles.ListImages.Add , CStr(name), picIcon.Image
    Next name
    Set tvwFiles.ImageList = imlFiles
End Sub

' The file of the tree's selected line in `files`; -1 for a folder or nothing.
Private Function ChosenFile() As Long
    ChosenFile = -1
    If tvwFiles.Nodes.Count = 0 Then Exit Function
    If tvwFiles.SelectedItem Is Nothing Then Exit Function
    If Left$(tvwFiles.SelectedItem.Key, 1) = "f" Then
        ChosenFile = CLng(Mid$(tvwFiles.SelectedItem.Key, 2))
    End If
End Function

Private Sub SelectFileInList()
    Dim i As Long
    settingLists = True
    For i = 0 To fileCount - 1
        If LCase$(files(i)) = LCase$(activePath) Then
            Set tvwFiles.SelectedItem = tvwFiles.Nodes("f" & CStr(i))
            tvwFiles.SelectedItem.EnsureVisible
            Exit For
        End If
    Next i
    settingLists = False
    SyncFileCommands
End Sub

Private Sub SyncFileCommands()
    cmdLink.Enabled = ExtensionOf(workspacePath) = "vbp"
    cmdUnlink.Enabled = cmdLink.Enabled And ChosenFile() > 0
    SyncCommands
End Sub

Private Sub tvwFiles_NodeClick(ByVal Node As MSComctlLib.Node)
    If Not settingLists Then SyncFileCommands
End Sub

' A double click on a file opens it; on the project or a folder, Windows opens
' or closes the branch.
Private Sub tvwFiles_DblClick()
    If ChosenFile() > 0 Or fileCount = 1 Then OpenChosenFile
End Sub

Private Sub tvwFiles_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        KeyCode = 0
        OpenChosenFile
    ElseIf KeyCode = 46 And cmdUnlink.Enabled Then
        cmdUnlink_Click
    End If
End Sub

Private Sub tvwFiles_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim item As Node
    If Button <> 2 Then Exit Sub
    Set item = tvwFiles.HitTest(X, Y)
    If Not item Is Nothing Then Set tvwFiles.SelectedItem = item
    SyncFileCommands
    mnuTreeOpen.Enabled = ChosenFile() >= 0
    mnuTreeCode.Enabled = mnuTreeOpen.Enabled
    mnuTreeObject.Enabled = False
    If ChosenFile() >= 0 Then
        mnuTreeObject.Enabled = ExtensionOf(files(ChosenFile())) = "frm"
    End If
    mnuTreeAdd.Enabled = cmdLink.Enabled
    mnuTreeRemove.Enabled = cmdUnlink.Enabled
    PopupMenu mnuTree
End Sub

Private Sub OpenChosenFile()
    If ChosenFile() >= 0 Then LoadDocument files(ChosenFile())
End Sub

Private Sub mnuTreeOpen_Click()
    OpenChosenFile
End Sub

Private Sub mnuTreeCode_Click()
    OpenChosenFile
    If designing Then ShowView False
End Sub

Private Sub mnuTreeObject_Click()
    OpenChosenFile
    If mnuDesign.Enabled Then mnuDesign_Click
End Sub

Private Sub mnuTreeAdd_Click()
    cmdLink_Click
End Sub

Private Sub mnuTreeRemove_Click()
    cmdUnlink_Click
End Sub

' ---- The open files: each is a document of `docks`, with controls of its own.

Private Function DocumentKey(ByVal index As Long) As String
    DocumentKey = "document" & CStr(index)
End Function

Private Function DocumentOf(ByVal key As String) As Long
    If Left$(key, 8) = "document" Then DocumentOf = CLng(Mid$(key, 9))
End Function

' Puts the variables of the file in use away, and takes those of another.
Private Sub UseDocument(ByVal index As Long)
    If index <> current Then
        documents(current).Path = activePath
        documents(current).Saved = savedText
        documents(current).Content = documentText
        documents(current).Shown = sourceShown
        documents(current).Designing = designing
        documents(current).Picked = picked
        documents(current).Known = sourceKnown
        documents(current).Margin = marginShown
        current = index
        activePath = documents(current).Path
        savedText = documents(current).Saved
        documentText = documents(current).Content
        sourceShown = documents(current).Shown
        designing = documents(current).Designing
        picked = documents(current).Picked
        sourceKnown = documents(current).Known
        marginShown = documents(current).Margin
    End If
    Set sourceBox = txtSource(current)
    Set marginBox = picMargin(current)
    Set layoutBox = picLayout(current)
End Sub

' The open file of this path, or 0.
Private Function FindDocument(ByVal path As String) As Long
    Dim i As Long
    If Len(path) = 0 Then Exit Function
    If LCase$(activePath) = LCase$(path) Then FindDocument = current: Exit Function
    For i = 1 To documentCount
        If i <> current And LCase$(documents(i).Path) = LCase$(path) Then FindDocument = i
    Next i
End Function

Private Function IsOpen(ByVal index As Long) As Boolean
    If index = current Then
        IsOpen = index > 0 And Len(activePath) > 0
    Else
        IsOpen = Len(documents(index).Path) > 0
    End If
End Function

' A place no open file has, with its controls.
Private Function FreeDocument() As Long
    Dim i As Long, pane As PictureBox, header As PictureBox
    For i = 1 To documentCount
        If Not IsOpen(i) Then FreeDocument = i: Exit Function
    Next i
    i = documentCount + 1
    ReDim Preserve documents(0 To i)
    ReDim Preserve undoLists(0 To i)
    Set undoLists(i) = New Collection
    Set pane = Controls.Add("VB.PictureBox", "paneDocument" & CStr(i))
    pane.BorderStyle = 0
    pane.TabStop = False
    Set header = Controls.Add("VB.PictureBox", "gripDocument" & CStr(i), pane)
    header.BorderStyle = 0
    header.BackColor = gripFiles.BackColor
    header.AutoRedraw = True
    header.TabStop = False
    header.Visible = True
    Load txtSource(i)
    Set txtSource(i).Container = pane
    ReDim Preserve codeViews(0 To i)
    Set codeViews(i) = New WfcCodeView
    codeViews(i).Colored = syntaxColors
    codeViews(i).Attach txtSource(i)
    Load picMargin(i)
    Set picMargin(i).Container = pane
    Load picLayout(i)
    Set picLayout(i).Container = pane
    documentCount = i
    docks.AddDocument DocumentKey(i), "", pane, header, 2400, 1500
    FreeDocument = i
End Function

' Brings an open file to the front and makes it the one in use.
Private Sub ActivateDocument(ByVal index As Long)
    If borrowing Then Exit Sub
    If index <> current Then
        If index > 0 Then
            If Not IsOpen(index) Then Exit Sub
        End If
        SyncSource
        UseDocument index
        SelectFileInList
        SyncView
        If designing Then RefreshLayouts
        ShowTitle
    End If
    If index = 0 Then Exit Sub
    If Not docks.IsShown(DocumentKey(index)) Then docks.SetOpen DocumentKey(index), True
End Sub

' The file's name on its tab, whose tooltip has the whole path. (The window's
' Tag has the name too, for those who read the window.)
Private Sub ShowTitle()
    Dim title As String
    title = FileTitle(activePath)
    If current > 0 And SourceChanged() Then title = title & " *"
    ShowTab title
End Sub

Private Sub ShowTab(ByVal title As String)
    If Me.Tag <> title Then Me.Tag = title
    If current = 0 Then Exit Sub
    docks.SetTitle DocumentKey(current), title
    docks.SetTip DocumentKey(current), activePath
End Sub

Private Function SourceChanged() As Boolean
    SourceChanged = documentText <> savedText
    If Not SourceChanged And Not designing Then SourceChanged = sourceBox.Text <> sourceShown
End Function

' Places the controls of a file in its panel. One that is not in use, beside
' it or in a window of its own, is used for the moment.
Private Sub PlaceDocument(ByVal index As Long)
    Dim before As Long, pane As PictureBox, top As Long, width As Long, height As Long
    If index < 1 Or index > documentCount Or borrowing Then Exit Sub
    If Not IsOpen(index) Then Exit Sub
    before = current
    borrowing = True
    UseDocument index
    Set pane = Controls("paneDocument" & CStr(index))
    top = docks.HeaderHeight
    width = pane.ScaleWidth
    height = pane.ScaleHeight - top
    If height < 240 Then height = 240
    sourceBox.Visible = Not designing
    layoutBox.Visible = designing
    PlaceSource 0, top, width, height
    layoutBox.Move 0, top, width, height
    If designing And index <> before Then
        itemsOf = 0
        If ReadLayout(documentText) Then DrawLayout
    End If
    UseDocument before
    borrowing = False
    ' The items and the frame that were drawn last are those a click asks for.
    If designing And itemsOf <> current Then
        Call ReadLayout(documentText)
        itemsOf = current
        DrawLayout
    End If
End Sub

Private Sub docks_Activated(ByVal Key As String)
    If DocumentOf(Key) = 0 Then Exit Sub
    ActivateDocument DocumentOf(Key)
    FocusDocument
End Sub

Private Sub FocusDocument()
    On Error Resume Next
    If designing Then layoutBox.SetFocus Else sourceBox.SetFocus
End Sub

Private Sub docks_Closing(ByVal Key As String, Cancel As Boolean)
    If DocumentOf(Key) = 0 Then Exit Sub
    Cancel = True
    CloseDocument DocumentOf(Key)
End Sub

Private Sub CloseDocument(ByVal index As Long)
    Dim i As Long
    ActivateDocument index
    If current <> index Or index = 0 Then Exit Sub
    Select Case AskToSave()
    Case vbCancel: Exit Sub
    Case vbNo: FollowDocument documentText, savedText
    End Select
    DropDocument
    For i = documentCount To 1 Step -1
        If IsOpen(i) And docks.IsShown(DocumentKey(i)) Then index = i
    Next i
    If Not IsOpen(index) Then index = 0
    If index > 0 Then
        ActivateDocument index
        FocusDocument
    Else
        SelectFileInList
        SyncView
        ShowTitle
    End If
    ArrangeEditor
End Sub

' Lets the file in use go; then none is.
Private Sub DropDocument()
    Dim index As Long, blank As DocumentInfo
    index = current
    showingSource = True
    sourceBox.Text = ""
    showingSource = False
    layoutBox.Cls
    UseDocument 0
    documents(index) = blank
    Set undoLists(index) = New Collection
    If itemsOf = index Then itemsOf = 0
    docks.SetOpen DocumentKey(index), False
End Sub

Private Sub CloseAll()
    Dim i As Long
    For i = 1 To documentCount
        If IsOpen(i) Then
            UseDocument i
            DropDocument
        End If
    Next i
    ShowView False
End Sub

' Asks for each file with unsaved changes. False: the user wants to stay.
Private Function MayCloseAll() As Boolean
    Dim i As Long, before As Long
    before = current
    SyncSource
    For i = 1 To documentCount
        If IsOpen(i) Then
            borrowing = True
            UseDocument i
            borrowing = False
            If documentText <> savedText Then
                UseDocument before
                ActivateDocument i
                If AskToSave() = vbCancel Then Exit Function
            End If
            UseDocument before
        End If
    Next i
    MayCloseAll = True
End Function

' Yes when nothing is unsaved (any more), No to give the changes up.
Private Function AskToSave() As Long
    SyncSource
    AskToSave = vbYes
    If documentText = savedText Then Exit Function
    AskToSave = MsgBox("Save changes to " & FileTitle(activePath) & "?", _
                       vbYesNoCancel Or vbQuestion, "WFC Editor")
    If AskToSave = vbYes Then
        If Not SaveDocument() Then AskToSave = vbCancel
    End If
End Function

Private Function NextDocument() As Long
    Dim i As Long
    NextDocument = current
    For i = 1 To documentCount
        If IsOpen((current + i - 1) Mod documentCount + 1) Then
            NextDocument = (current + i - 1) Mod documentCount + 1
            Exit Function
        End If
    Next i
End Function

Private Sub mnuClose_Click()
    If current > 0 Then CloseDocument current
End Sub

Private Sub mnuCloseAll_Click()
    If Not MayCloseAll() Then Exit Sub
    CloseAll
    SelectFileInList
    ShowTitle
End Sub

Private Sub mnuSaveAll_Click()
    Call SaveAll
End Sub

Private Sub mnuNextDocument_Click()
    ActivateDocument NextDocument()
    FocusDocument
End Sub

' The Window menu lists the open files. Its items come and go here, as files
' open and close: a menu's own Click may not load, show or hide them (388).
Private Sub ListOpenFiles()
    Dim i As Long, last As Long
    last = mnuDocument.UBound
    For i = 1 To documentCount
        If i > last Then Load mnuDocument(i)
        mnuDocument(i).Visible = IsOpen(i)
    Next i
    mnuDocumentSeparator.Visible = current > 0
End Sub

' Their names and the mark of the current one, as the menu opens.
Private Sub mnuWindow_Click()
    Dim i As Long, title As String
    For i = 1 To mnuDocument.UBound
        If i <= documentCount Then
            If IsOpen(i) Then
                title = docks.TitleOf(DocumentKey(i))
                mnuDocument(i).Caption = Replace(title, "&", "&&")
                mnuDocument(i).Checked = i = current
            End If
        End If
    Next i
End Sub

Private Sub mnuDocument_Click(Index As Integer)
    ActivateDocument Index
    FocusDocument
End Sub

Private Sub txtSource_GotFocus(Index As Integer)
    ActivateDocument Index
End Sub

Private Sub picLayout_GotFocus(Index As Integer)
    ActivateDocument Index
End Sub

Private Sub LoadDocument(ByVal path As String)
    Dim text As String, index As Long
    index = FindDocument(path)
    If index > 0 Then
        ActivateDocument index
        FocusDocument
        Exit Sub
    End If
    If IsBinary(path) Then ShowBinary path: Exit Sub
    If Not IsSource(path) Then
        EditorStatus "This project member is a binary resource."
        Exit Sub
    End If
    If Not ReadFileText(path, text) Then
        EditorStatus "Cannot open " & FileTitle(path)
        Exit Sub
    End If
    If InStr(text, Chr$(0)) > 0 Then
        EditorStatus "This file is not supported as text."
        Exit Sub
    End If
    SyncSource
    index = FreeDocument()
    UseDocument index
    activePath = path
    documents(index).Path = path
    savedText = text
    documentText = text
    ForgetUndo
    picked = 0
    marginShown = ""
    docks.SetTitle DocumentKey(index), FileTitle(path)
    docks.Places.DockCentre DocumentKey(index)
    SelectFileInList
    EditorStatus "Opened " & FileTitle(path)
    ShowView ExtensionOf(path) = "frm"
    FocusDocument
    QueueLint path
End Sub

Private Function WindowsLines(ByVal text As String) As String
    WindowsLines = Replace(Replace(text, vbCrLf, vbLf), vbLf, vbCrLf)
End Function

Private Sub SyncSource()
    Dim content As String
    If designing Or Len(activePath) = 0 Then Exit Sub
    content = sourceBox.Text
    If content = sourceShown Then Exit Sub
    If LineEnding(savedText) = vbCrLf Then
        documentText = WindowsLines(content)
    Else
        documentText = Replace(content, vbCrLf, vbLf)
    End If
    ForgetUndo
End Sub

Private Sub txtSource_Change(Index As Integer)
    Dim text As String
    If showingSource Or borrowing Then Exit Sub
    If Index <> current Then ActivateDocument Index
    If Index <> current Or Len(activePath) = 0 Or designing Then Exit Sub
    codeViews(Index).TextChanged
    QueueLint activePath
    ShowTab FileTitle(activePath) & " *"
    If FileHasBreakpoints(FileTitle(activePath)) Then
        text = sourceBox.Text
        If MoveBreakpoints(FileTitle(activePath), sourceKnown, text, _
                           sourceBox.SelStart + sourceBox.SelLength) Then SyncCommands
        sourceKnown = text
    End If
    DrawMargin False
End Sub

' Lines that came or went without typing in the source (a layout change, or
' edits that are given up) move the breakpoints too.
Private Sub FollowDocument(ByVal before As String, ByVal after As String)
    Call MoveBreakpoints(FileTitle(activePath), WindowsLines(before), _
                         WindowsLines(after), -1)
End Sub

Private Function SaveDocument() As Boolean
    Dim problem As String
    SyncSource
    If documentText <> savedText Then
        problem = SaveEditorFile(activePath, savedText, documentText)
        If Len(problem) > 0 Then
            EditorStatus problem
            Exit Function
        End If
        savedText = documentText
        If designing Or sourceBox.Text = WindowsLines(documentText) Then
            sourceShown = sourceBox.Text
        End If
        If activePath = workspacePath And ExtensionOf(workspacePath) = "vbp" Then
            LoadFileList
            SelectFileInList
        End If
        EditorStatus "Saved " & FileTitle(activePath)
        QueueLint activePath
        If docks.IsShown("git") Then RefreshGit
    End If
    ShowTitle
    SaveDocument = True
End Function

' Saves every file that has changes, then uses the same one again.
Private Function SaveAll() As Boolean
    Dim i As Long, before As Long
    before = current
    SaveAll = True
    SyncSource
    For i = 1 To documentCount
        If SaveAll And IsOpen(i) Then
            borrowing = True
            UseDocument i
            If documentText <> savedText Then SaveAll = SaveDocument()
            UseDocument before
            borrowing = False
        End If
    Next i
    SelectFileInList
    ShowTitle
End Function

' Before the project file changes on the disk: what the user wrote in it.
Private Function SaveProjectFile() As Boolean
    SaveProjectFile = SaveFile(workspacePath)
End Function

' Writes what the user changed in a file that is open; true when it is not.
Private Function SaveFile(ByVal path As String) As Boolean
    Dim before As Long
    SaveFile = True
    If FindDocument(path) = 0 Then Exit Function
    before = current
    SyncSource
    borrowing = True
    UseDocument FindDocument(path)
    SaveFile = SaveDocument()
    UseDocument before
    borrowing = False
    ShowTitle
End Function

' And after it: its text on the disk.
Private Sub ReloadProjectFile()
    ReloadFile workspacePath
End Sub

Private Sub ReloadFile(ByVal path As String)
    Dim before As Long, text As String
    If FindDocument(path) = 0 Then Exit Sub
    If Not ReadFileText(path, text) Then Exit Sub
    before = current
    SyncSource
    borrowing = True
    UseDocument FindDocument(path)
    savedText = text
    documentText = text
    ForgetUndo
    ShowSource
    UseDocument before
    borrowing = False
    ShowTitle
End Sub

Private Sub SaveActiveFile()
    If Len(activePath) > 0 Then Call SaveDocument
End Sub

Private Sub cmdLink_Click()
    Dim path As String, problem As String, detail As String
    path = PickPath("Add an existing project member", _
        "Project members|*.frm;*.bas;*.cls;*.ctl;*.res|All files|*.*", "", False)
    If Len(path) = 0 Then Exit Sub
    If Not SaveProjectFile() Then Exit Sub
    problem = AddMember(workspacePath, path, detail)
    AfterProjectEdit problem, detail
End Sub

Private Sub cmdUnlink_Click()
    Dim path As String, problem As String, detail As String
    If ChosenFile() < 1 Then Exit Sub
    path = files(ChosenFile())
    If MsgBox("Remove this entry from the project?", vbYesNo Or vbQuestion, _
              "WFC Editor") <> vbYes Then Exit Sub
    If Not SaveProjectFile() Then Exit Sub
    problem = RemoveMember(workspacePath, path, detail)
    AfterProjectEdit problem, detail
End Sub

Private Sub AfterProjectEdit(ByVal problem As String, ByVal detail As String)
    If Len(problem) > 0 Then
        EditorStatus problem
        Exit Sub
    End If
    ReloadProjectFile
    LoadFileList
    FillParts
    SelectFileInList
    LintProject
    EditorStatus detail
End Sub

Private Sub ShowView(ByVal wantDesign As Boolean)
    designing = wantDesign
    SyncView
    If designing Then
        RefreshLayouts
    ElseIf current > 0 Then
        ShowSource
    End If
    ArrangeEditor
    ShowTitle
End Sub

Private Sub ShowSource()
    showingSource = True
    sourceBox.Text = WindowsLines(documentText)
    showingSource = False
    codeViews(current).TextChanged
    sourceShown = sourceBox.Text
    sourceKnown = sourceShown
End Sub

' The commands and panels that go with the view of the file in use.
Private Sub SyncView()
    docks.SetAvailable "properties", designing
    docks.SetAvailable "toolbox", designing
    SyncFileCommands
    If designing Then
        stsEditor.Panels("mode").Text = "Design"
    ElseIf Len(activePath) > 0 Then
        stsEditor.Panels("mode").Text = "Source"
    Else
        stsEditor.Panels("mode").Text = ""
    End If
End Sub

Private Sub RefreshLayouts()
    Dim i As Long, label As String, kind As String
    settingLists = True
    cboObjects.Clear
    itemsOf = current
    If ReadLayout(documentText) Then
        For i = 0 To ItemCount - 1
            label = Items(i).Name
            If Len(Items(i).Index) > 0 Then label = label & "(" & Items(i).Index & ")"
            kind = Items(i).Kind
            cboObjects.AddItem label & " " & Mid$(kind, InStr(kind, ".") + 1)
        Next i
        If picked >= ItemCount Then picked = 0
        cboObjects.ListIndex = picked
    Else
        EditorStatus "Cannot read this form header. Open Source to edit it."
    End If
    settingLists = False
    ShowProperties
    DrawLayout
End Sub

Private Sub cboObjects_Click()
    If settingLists Or cboObjects.ListIndex < 0 Then Exit Sub
    PickObject cboObjects.ListIndex
End Sub

' ---- The properties of the item that is selected

Private Sub ShowProperties()
    Dim i As Long, shown As String
    mnuDelete.Enabled = designing And picked > 0
    grid.Clear
    If ItemCount > 0 Then
        ReadProperties documentText, picked, SourceOf(Items(picked).Kind)
        grid.AddRow "(Name)", "(Name)", Items(picked).Name, "text"
        For i = 0 To PropertyCount - 1
            shown = ShownProperty(i, activePath)
            grid.AddRow Properties(i).Name, _
                Properties(i).Name, shown, PropertyRow(i, shown), _
                PropertyDiffers(i, picked, activePath), PropertyChoices(i), PropertySwatch(i)
        Next i
    End If
    grid.Finish
End Sub

Private Sub grid_Changed(ByVal Key As String, ByVal Value As String, _
                               ByVal Index As Long)
    Dim changed As String, problem As String, before As String
    If ItemCount = 0 Then Exit Sub
    If Key = "(Name)" Then
        before = Items(picked).Name
        changed = RenamedItem(documentText, picked, Value, problem)
        If Len(problem) = 0 And changed <> documentText Then
            CommitLayout changed
            EditorStatus "Renamed " & before & ". Code that uses the old name does not change."
        End If
    Else
        changed = ChangedProperty(documentText, picked, PropertyIndex(Key), Value, Index, _
                                  problem)
        If Len(problem) = 0 Then CommitLayout changed
    End If
    If Len(problem) > 0 Then EditorStatus problem
End Sub

Private Sub grid_ResetRow(ByVal Key As String)
    If ItemCount = 0 Or PropertyIndex(Key) < 0 Then Exit Sub
    CommitLayout ResetProperty(documentText, picked, PropertyIndex(Key))
End Sub

' The dialog of a row.
Private Sub grid_MoreClick(ByVal Key As String)
    Dim index As Long, title As String, color As Long, value As String, before As String
    Dim changed As String, problem As String, path As String
    index = PropertyIndex(Key)
    If ItemCount = 0 Or index < 0 Then Exit Sub
    title = Items(picked).Name & "." & Key
    Select Case Properties(index).Kind
    Case "c"
        color = PropertyColor(index)
        If Not frmWfcColors.Pick(color, title, Me, dlgFile) Then Exit Sub
        changed = ChangedProperty(documentText, picked, index, CStr(color), -1, problem)
    Case "f"
        If Not PickFont(index) Then Exit Sub
        changed = WithFont(documentText, picked, index, dlgFile.FontName, dlgFile.FontSize, _
            dlgFile.FontBold, dlgFile.FontItalic, dlgFile.FontUnderline, dlgFile.FontStrikethru)
    Case "p"
        path = PickPath("Load a picture for " & title, "Pictures|*.bmp;*.dib;*.ico;*.cur;" & _
            "*.gif;*.jpg;*.jpeg;*.wmf;*.emf|All files|*.*", "", False)
        If Len(path) = 0 Then Exit Sub
        If Not ReadFileText(path, value) Then
            EditorStatus "Cannot read " & FileTitle(path) & "."
            Exit Sub
        End If
        changed = WithBinary(documentText, picked, index, activePath, value, problem)
    Case "l", "i"
        value = ListLines(index, activePath)
        before = value
        If Not frmValue.Edit(value, title, "One item to a line", Me) Then Exit Sub
        If value = before Then Exit Sub
        changed = WithBinary(documentText, picked, index, activePath, value, problem)
    Case Else
        value = ShownProperty(index, activePath)
        before = value
        If Not frmValue.Edit(value, title, "", Me) Then Exit Sub
        If value = before Then Exit Sub
        If InStr(value, vbLf) > 0 Then
            changed = WithBinary(documentText, picked, index, activePath, value, problem)
        Else
            changed = ChangedProperty(documentText, picked, index, value, -1, problem)
        End If
    End Select
    If Len(problem) > 0 Then EditorStatus problem Else CommitLayout changed
End Sub

' Windows' font dialog; the answer stays in dlgFile.
Private Function PickFont(ByVal index As Long) As Boolean
    Dim answer() As String
    FontToDialog index, dlgFile
    ' (The tests have no user to choose: `Font=name,size,bold,italic`.)
    If Len(EditorSetting("Test", "Font", "")) > 0 Then
        answer = Split(EditorSetting("Test", "Font", ""), ",")
        dlgFile.FontName = answer(0)
        dlgFile.FontSize = Val(answer(1))
        dlgFile.FontBold = answer(2) = "1"
        dlgFile.FontItalic = answer(3) = "1"
        PickFont = True
        Exit Function
    End If
    On Error GoTo Cancelled
    dlgFile.CancelError = True
    dlgFile.Flags = 257
    dlgFile.ShowFont
    PickFont = True
Cancelled:
End Function

Private Function InComponentTray(ByVal id As Long) As Boolean
    If IsMenu(id) Then Exit Function    ' the menus are on the form's menu bar
    InComponentTray = Items(id).W <= 0 Or Items(id).H <= 0
End Function

Private Sub DrawPlaceholder(ByVal id As Long, ByVal x As Double, ByVal y As Double, _
    ByVal w As Double, ByVal h As Double)
    Dim label As String, note As String, capacity As Long
    If w <= 0 Or h <= 0 Then Exit Sub
    label = Items(id).Name
    Select Case LCase$(Items(id).Kind)
    Case "vb.timer": note = "Timer"
    Case "vb.image": note = "Image"
    Case "vb.ole": note = "OLE container"
    Case "mscomdlg.commondialog", "comctllib.imagelist", "mscomctllib.imagelist": note = Items(id).Kind
    Case Else
        note = Items(id).Kind
        If Left$(LCase$(note), 3) <> "vb." And Left$(LCase$(note), 11) <> "mscomctllib" Then
            note = "Unsupported " & note
        End If
    End Select
    layoutBox.Line (x, y)-(x + w, y + h), &HF9F5F0, BF
    layoutBox.Line (x, y)-(x + w, y + h), &H9C8F81, B
    capacity = Int(w / 105)
    layoutBox.CurrentX = x + 45
    layoutBox.CurrentY = y + 15
    If h >= 315 Then
        layoutBox.Print RTrim$(Left$(label, capacity))
        layoutBox.CurrentX = x + 45
        layoutBox.CurrentY = y + 200
        layoutBox.Print RTrim$(Left$(note, capacity))
    Else
        layoutBox.Print RTrim$(Left$(label & " | " & note, capacity))
    End If
End Sub

Private Sub DrawLayout()
    Dim i As Long, x As Double, y As Double, w As Double, h As Double
    Dim formRight As Double, formBottom As Double
    Dim selectionX As Double, selectionY As Double
    Dim selectionW As Double, selectionH As Double
    Dim trays As Long, columns As Long, room As Double, pixelX As Double, pixelY As Double
    Dim left As Long, top As Long, right As Long, bottom As Long, framed As Boolean
    layoutBox.Cls
    If ItemCount = 0 Then Exit Sub
    pixelX = Screen.TwipsPerPixelX
    pixelY = Screen.TwipsPerPixelY
    w = Items(0).W
    h = Items(0).H
    If w <= 0 Then w = 4800
    If h <= 0 Then h = 3600
    framed = MakeFrame(hwnd, activePath, CLng(w / pixelX), CLng(h / pixelY))
    layoutBox.Tag = IIf(framed, FrameSummary(), "no frame")
    If framed Then
        ' Windows does not make a window narrower than its title bar needs.
        If FrameWide * pixelX > w + pixelX Then w = FrameWide * pixelX
    End If
    For i = 1 To ItemCount - 1
        If InComponentTray(i) Then trays = trays + 1
    Next i
    columns = Int((layoutBox.ScaleWidth - Margin) / 2280)
    If columns < 1 Then columns = 1
    room = layoutBox.ScaleHeight - 2 * Margin
    If trays > 0 Then room = room - 180 - ((trays + columns - 1) \ columns) * 525
    If room < layoutBox.ScaleHeight / 2 Then room = layoutBox.ScaleHeight / 2
    scaleFactor = 1
    x = w + (FrameLeft + FrameRight) * pixelX
    y = h + (FrameTop + FrameBottom) * pixelY
    If x > layoutBox.ScaleWidth - 2 * Margin Then
        scaleFactor = (layoutBox.ScaleWidth - 2 * Margin) / x
    End If
    If y * scaleFactor > room Then scaleFactor = room / y
    If scaleFactor <= 0 Then Exit Sub
    w = CLng(w * scaleFactor / pixelX) * pixelX
    h = CLng(h * scaleFactor / pixelY) * pixelY
    clientX = (CLng(Margin / pixelX) + CLng(FrameLeft * scaleFactor)) * pixelX
    clientY = (CLng(Margin / pixelY) + CLng(FrameTop * scaleFactor)) * pixelY
    formRight = clientX + w
    formBottom = clientY + h
    frameEndX = formRight + CLng(FrameRight * scaleFactor) * pixelX
    frameEndY = formBottom + CLng(FrameBottom * scaleFactor) * pixelY
    layoutBox.Line (clientX, clientY)-(formRight - pixelX, formBottom - pixelY), _
        WindowsFormColor(), BF
    If framed Then
        DrawFrame layoutBox.hdc, CLng(clientX / pixelX), CLng(clientY / pixelY), _
                  CLng(w / pixelX), CLng(h / pixelY), scaleFactor
    End If
    trays = 0
    For i = 1 To ItemCount - 1
        w = 0
        If InComponentTray(i) Then
            x = Margin + (trays Mod columns) * 2280
            y = frameEndY + 180 + (trays \ columns) * 525
            w = 2160
            h = 435
            trays = trays + 1
            DrawPlaceholder i, x, y, w, h
        ElseIf IsMenu(i) Then
            If MenuBarArea(i, left, top, right, bottom) Then
                x = clientX + left * scaleFactor * pixelX
                y = clientY + top * scaleFactor * pixelY
                w = (right - left) * scaleFactor * pixelX
                h = (bottom - top - 1) * scaleFactor * pixelY
            End If
        Else
            x = clientX + Items(i).AbsX * scaleFactor
            y = clientY + Items(i).AbsY * scaleFactor
            w = Items(i).W * scaleFactor
            h = Items(i).H * scaleFactor
            If Not PaintNativePreview(layoutBox, activePath, i, x, y, w, h, clientX, _
                                      clientY, formRight, formBottom, scaleFactor) Then
                DrawPlaceholder i, x, y, w, h
            End If
        End If
        If i = picked Then
            selectionX = x: selectionY = y
            selectionW = w: selectionH = h
        End If
    Next i
    If Not framed Or FrameOutline >= 0 Then
        x = clientX - CLng(FrameLeft * scaleFactor) * pixelX - pixelX
        y = clientY - CLng(FrameTop * scaleFactor) * pixelY - pixelY
        If framed Then
            layoutBox.Line (x, y)-(frameEndX, frameEndY), FrameOutline, B
            If FrameRounded Then
                RoundCorners layoutBox.hdc, CLng(x / pixelX), CLng(y / pixelY), _
                             CLng(frameEndX / pixelX), CLng(frameEndY / pixelY), _
                             PreviewColor(layoutBox.BackColor), scaleFactor / pixelX
            End If
        Else
            layoutBox.Line (x, y)-(frameEndX, frameEndY), &H605448, B
        End If
    End If
    If picked = 0 Then
        DrawHandle frameEndX, (clientY + formBottom) / 2
        DrawHandle (clientX + formRight) / 2, frameEndY
        DrawHandle frameEndX, frameEndY
    ElseIf selectionW > 0 Then
        layoutBox.Line (selectionX, selectionY)- _
            (selectionX + selectionW, selectionY + selectionH), &HA16A13, B
    End If
End Sub

' A selected form has handles where the pointer can resize it.
Private Sub DrawHandle(ByVal x As Double, ByVal y As Double)
    layoutBox.Line (x - 15, y - 45)-(x + 75, y + 45), &HA16A13, BF
End Sub

' The edge of the form's window at a point: 1 right, 2 bottom, 3 both.
Private Function FrameEdgeAt(ByVal x As Single, ByVal y As Single) As Long
    If ItemCount = 0 Or scaleFactor <= 0 Then Exit Function
    If x < clientX Or y < Margin Or x > frameEndX + 120 Or y > frameEndY + 120 Then
        Exit Function
    End If
    If x >= frameEndX - 45 Then FrameEdgeAt = 1
    If y >= frameEndY - 45 Then FrameEdgeAt = FrameEdgeAt + 2
End Function

' The outline that follows the pointer; drawing it again takes it away.
Private Sub DrawSizeOutline()
    layoutBox.DrawMode = 6
    layoutBox.Line (Margin, Margin)-(outlineX, outlineY), , B
    layoutBox.DrawMode = 13
End Sub

Private Sub MoveSizeOutline(ByVal x As Single, ByVal y As Single)
    Dim least As Single
    least = clientX + 240 * scaleFactor
    If (resizing And 1) = 0 Then x = frameEndX
    If x < least Then x = least
    least = clientY + 15
    If (resizing And 2) = 0 Then y = frameEndY
    If y < least Then y = least
    outlineX = x
    outlineY = y
End Sub

Private Sub picLayout_MouseDown(Index As Integer, Button As Integer, Shift As Integer, _
                                X As Single, Y As Single)
    Dim i As Long, tx As Double, ty As Double, chosen As Long
    ActivateDocument Index
    If Button <> 1 Or scaleFactor <= 0 Or ItemCount = 0 Then Exit Sub
    If Len(tool) > 0 Then
        ' A tool of the toolbox: the drag gives the control its place.
        drawing = True
        startX = X
        startY = Y
        outlineX = X
        outlineY = Y
        DrawPartOutline
        Exit Sub
    End If
    tx = (X - clientX) / scaleFactor
    ty = (Y - clientY) / scaleFactor
    resizing = FrameEdgeAt(X, Y)
    picked = 0
    If resizing = 0 Then
        chosen = MenuBarItemAt(Int(tx / Screen.TwipsPerPixelX), _
                               Int(ty / Screen.TwipsPerPixelY))
        picked = chosen
        If chosen = 0 Then
            For i = ItemCount - 1 To 1 Step -1
                If tx >= Items(i).AbsX And tx < Items(i).AbsX + Items(i).W And _
                   ty >= Items(i).AbsY And ty < Items(i).AbsY + Items(i).H Then
                    picked = i
                    Exit For
                End If
            Next i
        End If
    End If
    dragging = picked > 0 And chosen = 0
    startX = X
    startY = Y
    PickObject picked
    If chosen > 0 Then
        ' The menu opens once this event is over, as it waits for the user.
        menuToOpen = chosen
        tmrMenu.Enabled = True
    ElseIf resizing <> 0 Then
        MoveSizeOutline frameEndX, frameEndY
        DrawSizeOutline
    End If
End Sub

Private Sub PickObject(ByVal id As Long)
    picked = id
    settingLists = True
    cboObjects.ListIndex = picked
    settingLists = False
    ShowProperties
    DrawLayout
End Sub

Private Sub picLayout_MouseMove(Index As Integer, Button As Integer, Shift As Integer, _
                                X As Single, Y As Single)
    Dim edge As Long
    If Index <> current Then Exit Sub
    If drawing Then
        If Button <> 1 Then drawing = False: DrawLayout: Exit Sub
        DrawPartOutline
        outlineX = X
        outlineY = Y
        DrawPartOutline
        EditorTip CStr(PartTwips(Abs(X - startX))) & " x " & _
            CStr(PartTwips(Abs(Y - startY))) & " twips"
        Exit Sub
    End If
    If resizing <> 0 And Button = 1 Then
        DrawSizeOutline
        MoveSizeOutline frameEndX + X - startX, frameEndY + Y - startY
        DrawSizeOutline
        EditorStatus SizedWidth() & " x " & SizedHeight() & " twips"
        Exit Sub
    End If
    If Button <> 0 Then Exit Sub
    If Len(tool) > 0 Then
        If layoutBox.MousePointer <> 2 Then layoutBox.MousePointer = 2
        Exit Sub
    End If
    edge = FrameEdgeAt(X, Y)
    Select Case edge
    Case 1: edge = 9
    Case 2: edge = 7
    Case 3: edge = 8
    End Select
    If layoutBox.MousePointer <> edge Then layoutBox.MousePointer = edge
End Sub

' The client size the outline stands for, in whole pixels.
Private Function SizedWidth() As String
    Dim pixel As Double
    pixel = Screen.TwipsPerPixelX
    SizedWidth = CStr(CLng(CLng((Items(0).W + (outlineX - frameEndX) / scaleFactor) _
                                / pixel) * pixel))
    If (resizing And 1) = 0 Or CLng(SizedWidth) < 1 Then SizedWidth = CStr(Items(0).W)
End Function

Private Function SizedHeight() As String
    Dim pixel As Double
    pixel = Screen.TwipsPerPixelY
    SizedHeight = CStr(CLng(CLng((Items(0).H + (outlineY - frameEndY) / scaleFactor) _
                                 / pixel) * pixel))
    If (resizing And 2) = 0 Or CLng(SizedHeight) < 1 Then SizedHeight = CStr(Items(0).H)
End Function

Private Sub picLayout_MouseUp(Index As Integer, Button As Integer, Shift As Integer, _
                              X As Single, Y As Single)
    Dim changed As String, dx As Long, dy As Long
    If Index <> current Then Exit Sub
    If drawing Then
        DrawPartOutline
        drawing = False
        PlacePart X, Y
        ' Ctrl keeps the tool for the next one, as in VB6.
        If (Shift And 2) = 0 Then palette.Selected = "": tool = ""
        Exit Sub
    End If
    If resizing <> 0 Then
        DrawSizeOutline
        MoveSizeOutline frameEndX + X - startX, frameEndY + Y - startY
        changed = documentText
        If Abs(X - startX) + Abs(Y - startY) >= 15 Then
            changed = ResizeForm(changed, SizedWidth(), SizedHeight())
        End If
        resizing = 0
        CommitLayout changed
        Exit Sub
    End If
    If Not dragging Then Exit Sub
    dragging = False
    If picked < 1 Or scaleFactor <= 0 Then Exit Sub
    If Abs(X - startX) + Abs(Y - startY) < 35 Then Exit Sub
    dx = CLng((X - startX) / scaleFactor)
    dy = CLng((Y - startY) / scaleFactor)
    If LCase$(Items(picked).Kind) = "vb.line" Then
        changed = ChangeLayoutValue(documentText, picked, "X1", CStr(Items(picked).X1 + dx))
        changed = ChangeLayoutValue(changed, picked, "Y1", CStr(Items(picked).Y1 + dy))
        changed = ChangeLayoutValue(changed, picked, "X2", CStr(Items(picked).X2 + dx))
        changed = ChangeLayoutValue(changed, picked, "Y2", CStr(Items(picked).Y2 + dy))
    Else
        changed = ChangeLayoutValue(documentText, picked, "Left", CStr(Items(picked).X + dx))
        changed = ChangeLayoutValue(changed, picked, "Top", CStr(Items(picked).Y + dy))
    End If
    CommitLayout changed
End Sub

' ---- New controls: drawn with a tool of the toolbox

Private Sub DrawPartOutline()
    layoutBox.DrawMode = 6
    If tool = "Line" Then
        layoutBox.Line (startX, startY)-(outlineX, outlineY)
    Else
        layoutBox.Line (startX, startY)-(outlineX, outlineY), , B
    End If
    layoutBox.DrawMode = 13
End Sub

' A distance of the drawing as twips of the form, in whole pixels.
Private Function PartTwips(ByVal distance As Double) As Long
    PartTwips = CLng(distance / scaleFactor / Screen.TwipsPerPixelX) * Screen.TwipsPerPixelX
End Function

' The new control where the drag was; after a click one of the usual size.
Private Sub PlacePart(ByVal x As Single, ByVal y As Single)
    Dim width As Long, height As Long, parent As Long, i As Long
    Dim left As Long, top As Long
    left = PartTwips(startX - clientX)
    top = PartTwips(startY - clientY)
    ' The frame or picture box below the start of the drag gets it.
    For i = 1 To ItemCount - 1
        If IsContainer(i) And left >= Items(i).AbsX And left < Items(i).AbsX + Items(i).W And _
           top >= Items(i).AbsY And top < Items(i).AbsY + Items(i).H Then parent = i
    Next i
    If Abs(x - startX) + Abs(y - startY) >= 90 Then
        width = PartTwips(x - startX)
        height = PartTwips(y - startY)
        If tool <> "Line" Then
            If width < 0 Then left = left + width
            If height < 0 Then top = top + height
            width = Abs(width)
            height = Abs(height)
            If width < 15 Then width = 15
            If height < 15 Then height = 15
        End If
    End If
    left = left - Items(parent).AbsX
    top = top - Items(parent).AbsY
    If left < 0 Then left = 0
    If top < 0 Then top = 0
    AddPart tool, parent, left, top, width, height
End Sub

Private Sub AddPart(ByVal kind As String, ByVal parent As Long, ByVal x As Long, _
                    ByVal y As Long, ByVal width As Long, ByVal height As Long)
    Dim changed As String, id As Long
    If ItemCount = 0 Then Exit Sub
    id = NextItemIn(parent)
    changed = AddLayoutItem(documentText, parent, kind, x, y, width, height)
    If Len(changed) = 0 Then Exit Sub
    picked = id
    CommitLayout WithObjectLine(changed, LibraryOf(kind))
    EditorStatus "Added " & Items(picked).Name & "."
End Sub

Private Sub palette_Chosen(ByVal Key As String)
    If Key = "+" Then
        If mnuComponents.Enabled Then mnuComponents_Click
        Exit Sub
    End If
    tool = Key
    If Len(tool) > 0 Then EditorTip "Draw the " & tool & " on the form, or click for the usual size."
End Sub

' A double click puts one of the usual size in the middle of the form, or of
' the container that is selected.
Private Sub palette_DoubleClicked(ByVal Key As String)
    Dim width As Long, height As Long, parent As Long, x As Long, y As Long
    If Len(Key) = 0 Or ItemCount = 0 Then Exit Sub
    If Not PartSize(Key, width, height) Then Exit Sub
    parent = ContainerOf(picked)
    If parent < 0 Then parent = 0
    x = ((Items(parent).W - width) \ 30) * 15
    y = ((Items(parent).H - height) \ 30) * 15
    If x < 0 Then x = 0
    If y < 0 Then y = 0
    AddPart Key, parent, x, y, 0, 0
    palette.Selected = ""
    tool = ""
End Sub

Private Sub palette_ContextMenu()
    ChoosePanes
End Sub

Private Sub picLayout_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index <> current Or Not designing Then Exit Sub
    Select Case KeyCode
    Case 27
        drawing = False
        palette.Selected = ""
        tool = ""
        layoutBox.MousePointer = 0
        DrawLayout
    Case 46: mnuDelete_Click
    End Select
End Sub

Private Sub EraseItem()
    Dim name As String, changed As String
    name = Items(picked).Name
    changed = WithoutLayoutItem(documentText, picked)
    picked = 0
    CommitLayout changed
    EditorStatus "Deleted " & name & ". Undo Layout brings it back."
End Sub

' A menu of the form's menu bar opens as when the program runs. Choosing an
' item goes to its Click procedure, as in the VB6 IDE.
Private Sub tmrMenu_Timer()
    Dim left As Long, top As Long, right As Long, bottom As Long
    Dim id As Long, x As Long, y As Long
    tmrMenu.Enabled = False
    id = menuToOpen
    menuToOpen = 0
    If Not designing Or id <= 0 Or id >= ItemCount Then Exit Sub
    If Not MenuBarArea(id, left, top, right, bottom) Then Exit Sub
    x = CLng(clientX / Screen.TwipsPerPixelX + left * scaleFactor)
    y = CLng(clientY / Screen.TwipsPerPixelY + bottom * scaleFactor)
    ScreenPoint layoutBox.hwnd, x, y
    id = ChooseFromMenu(hwnd, id, x, y)
    If id > 0 Then ShowClickProcedure id
End Sub

' Opens the source at the object's Click procedure, and writes an empty one
' when there is none.
Private Sub ShowClickProcedure(ByVal id As Long)
    Dim head As String, name As String, source As String, at As Long, ending As String
    PickObject id
    name = Items(id).Name & "_Click"
    head = "Sub " & name & "("
    source = WindowsLines(documentText)
    at = FindProcedure(source, head)
    If at = 0 Then
        If toolMode = "debug" Then
            EditorStatus "End the program to write " & name & "."
            Exit Sub
        End If
        ending = LineEnding(documentText)
        If Right$(documentText, 1) <> vbLf Then documentText = documentText & ending
        documentText = documentText & ending & "Private " & head
        If Len(Items(id).Index) > 0 Then documentText = documentText & "Index As Integer"
        documentText = documentText & ")" & ending & "    " & ending & "End Sub" & ending
        ForgetUndo
        source = WindowsLines(documentText)
        at = FindProcedure(source, head)
    End If
    ShowView False
    at = InStr(at, source, vbLf)
    If at = 0 Then at = Len(source)
    Do While Mid$(source, at + 1, 1) = " "
        at = at + 1
    Loop
    sourceBox.SelStart = at
    sourceBox.SelLength = 0
    On Error Resume Next
    sourceBox.SetFocus
End Sub

' Where the procedure's line starts to name it, or 0.
Private Function FindProcedure(ByVal source As String, ByVal head As String) As Long
    Dim at As Long, start As Long, before As String
    at = InStr(1, source, head, vbTextCompare)
    Do While at > 0
        start = InStrRev(source, vbLf, at)
        before = LCase$(Trim$(Mid$(source, start + 1, at - start - 1)))
        If before = "" Or before = "private" Or before = "public" Or _
           before = "friend" Or before = "private static" Then
            FindProcedure = at
            Exit Function
        End If
        at = InStr(at + 1, source, head, vbTextCompare)
    Loop
End Function

' The toolbox: the controls of Visual Basic, then those of the libraries and
' the user controls of the project.
Private Sub FillParts()
    Dim entries() As KeyEntry, n As Long, i As Long, name As Variant, before As String
    Dim project As String, control As String, path As String, first As Boolean
    before = tool
    partCount = 0
    ForgetClasses
    palette.Clear
    palette.AddGroup "Visual Basic"
    palette.AddButton "", "Pointer", "tool:"
    For Each name In Array("PictureBox", "Label", "TextBox", "Frame", "CommandButton", _
                           "CheckBox", "OptionButton", "ComboBox", "ListBox", "HScrollBar", _
                           "VScrollBar", "Timer", "DriveListBox", "DirListBox", _
                           "FileListBox", "Shape", "Line", "Image")
        KnowPart name, "", ""
    Next name
    If ExtensionOf(workspacePath) = "vbp" Then
        n = ReadKeyFile(workspacePath, entries)
        For i = 0 To n - 1
            If LCase$(entries(i).Key) = "name" Then project = Unquote(entries(i).Value)
        Next i
        For i = 0 To n - 1
            If LCase$(entries(i).Key) = "object" Then
                path = ControlFile(entries(i).Value, FolderOf(workspacePath))
                first = True
                For Each name In Split(ControlClasses(entries(i).Value, _
                                                      FolderOf(workspacePath)), " ")
                    If first Then palette.AddGroup LibraryTitle(Split(name, ".")(0))
                    first = False
                    KnowPart name, entries(i).Value, path
                Next name
            End If
        Next i
        first = True
        For i = 0 To n - 1
            If LCase$(entries(i).Key) = "usercontrol" Then
                path = ResolvePath(FolderOf(workspacePath), _
                                   Unquote(MemberFile(entries(i).Value)))
                control = ObjectName(path)
                If Len(control) > 0 And Len(project) > 0 Then
                    If first Then palette.AddGroup project
                    first = False
                    KnowPart project & "." & control, "", path
                End If
            End If
        Next i
    End If
    palette.AddGroup "More"
    palette.AddCommand "+", "Add or remove control libraries (Ctrl+T)", "tool:+"
    palette.SetEnabled "+", ExtensionOf(workspacePath) = "vbp"
    palette.Selected = before
    If palette.Selected <> before Then palette.Selected = ""
    tool = palette.Selected
    palette.Place 0, 330, paneToolbox.ScaleWidth, paneToolbox.ScaleHeight - 330
End Sub

Private Sub KnowPart(ByVal kind As String, ByVal library As String, ByVal source As String)
    ReDim Preserve parts(0 To partCount)
    parts(partCount).Kind = kind
    parts(partCount).Library = library
    parts(partCount).Source = source
    partCount = partCount + 1
    If ExtensionOf(source) <> "ctl" Then KnowToolIcon kind, source
    palette.AddButton kind, Mid$(kind, InStr(kind, ".") + 1), "tool:" & kind
End Sub

' What the project says about the library of a control of the toolbox.
Private Function LibraryOf(ByVal kind As String) As String
    Dim i As Long
    For i = 0 To partCount - 1
        If LCase$(parts(i).Kind) = LCase$(kind) Then LibraryOf = parts(i).Library
    Next i
End Function

' The file that describes a control: its library, or its source. A form without
' its project names the libraries itself.
Private Function SourceOf(ByVal kind As String) As String
    Dim i As Long, lines() As String, value As String
    If LCase$(Left$(kind, 3)) = "vb." Then Exit Function
    For i = 0 To partCount - 1
        If LCase$(parts(i).Kind) = LCase$(kind) Then SourceOf = parts(i).Source: Exit Function
    Next i
    lines = Split(Replace(documentText, vbCr, ""), vbLf)
    For i = 0 To UBound(lines)
        If LCase$(Left$(LTrim$(lines(i)), 6)) = "begin " Then Exit For
        If LCase$(Left$(lines(i), 6)) = "object" Then
            value = Replace(Trim$(Mid$(lines(i), InStr(lines(i), "=") + 1)), """", "")
            If InStr(1, " " & ControlClasses(value, FolderOf(activePath)) & " ", _
                     " " & kind & " ", vbTextCompare) > 0 Then
                SourceOf = ControlFile(value, FolderOf(activePath))
                Exit Function
            End If
        End If
    Next i
End Function

' ---- Dialogs for the project file and for binary files.

Private Sub mnuProjectProperties_Click()
    Dim text As String, problem As String
    If Not SaveProjectFile() Then Exit Sub
    If Not ReadFileText(workspacePath, text) Then
        EditorStatus "Cannot read " & FileTitle(workspacePath) & "."
        Exit Sub
    End If
    frmProject.Prepare workspacePath, text
    frmProject.Show vbModal, Me
    If frmProject.Accepted Then
        If frmProject.Text <> text Then
            problem = SaveEditorFile(workspacePath, text, frmProject.Text)
            AfterProjectEdit problem, "Changed the properties of " & FileTitle(workspacePath) & "."
        End If
    End If
    Unload frmProject
End Sub

Private Sub mnuComponents_Click()
    ShowLibraries True
End Sub

Private Sub mnuReferences_Click()
    ShowLibraries False
End Sub

Private Sub ShowLibraries(ByVal controls As Boolean)
    If Not SaveProjectFile() Then Exit Sub
    Screen.MousePointer = 11
    frmComponents.Prepare workspacePath, controls
    Screen.MousePointer = 0
    frmComponents.Show vbModal, Me
    If frmComponents.Changed Then AfterProjectEdit "", frmComponents.Report
    Unload frmComponents
End Sub

Private Function IsBinary(ByVal path As String) As Boolean
    Select Case ExtensionOf(path)
    Case "frx", "ctx", "pgx", "dox", "dsx", "res": IsBinary = True
    End Select
End Function

' The form or resource file whose binary data the command shows: the one
' selected in the tree, or the one in use.
Private Function BinaryPath() As String
    If ChosenFile() >= 0 Then BinaryPath = files(ChosenFile())
    If Len(BinaryPath) = 0 Or ExtensionOf(BinaryPath) = "vbp" Then BinaryPath = activePath
    Select Case ExtensionOf(BinaryPath)
    Case "frm", "ctl", "pag", "dob", "res"
    Case Else: BinaryPath = ""
    End Select
End Function

Private Sub mnuBinary_Click()
    If Len(BinaryPath()) > 0 Then ShowBinary BinaryPath()
End Sub

Private Sub mnuTreeBinary_Click()
    mnuBinary_Click
End Sub

' The records of a binary file. They belong to the form file beside it, whose
' text on the disk they change.
Private Sub ShowBinary(ByVal path As String)
    Dim form As String
    form = path
    If ExtensionOf(path) <> "res" And IsBinary(path) Then form = TextFileFor(path)
    If Len(form) = 0 Or Not FileExists(form) Then
        EditorStatus "The form of " & FileTitle(path) & " is missing."
        Exit Sub
    End If
    If Not SaveFile(form) Then Exit Sub
    If frmRecords.Prepare(form) Then
        frmRecords.Show vbModal, Me
        If frmRecords.Changed Then
            ReloadFile form
            If current > 0 And LCase$(activePath) = LCase$(form) Then ShowView designing
            EditorStatus "Changed the binary data of " & FileTitle(form) & "."
        End If
    End If
    Unload frmRecords
End Sub

' ---- The linter: marks under the source, and the list of problems.

' Looks at a file soon: when the user pauses, for the one that is typed in.
Private Sub QueueLint(ByVal path As String)
    If Not checkCode Or Not CanLint(path) Then Exit Sub
    lintQueue = path & vbLf & Replace(lintQueue, path & vbLf, "")
    tmrLint.Enabled = False
    tmrLint.Interval = 500
    tmrLint.Enabled = True
End Sub

Private Sub LintProject()
    Dim i As Long
    For i = fileCount - 1 To 0 Step -1
        QueueLint files(i)
    Next i
End Sub

' One file at each tick, so that the editor stays quick.
Private Sub tmrLint_Timer()
    Dim path As String, at As Long, text As String, wrong As String, index As Long
    at = InStr(lintQueue, vbLf)
    If at > 0 Then
        path = Left$(lintQueue, at - 1)
        lintQueue = Mid$(lintQueue, at + 1)
        index = FindDocument(path)
        If index = 0 Then
            If ReadFileText(path, text) Then wrong = CheckSource(path, text)
        Else
            If index <> current Then
                text = documents(index).Content
            ElseIf designing Then
                text = documentText
            Else
                text = sourceBox.Text
            End If
            wrong = CheckSource(path, text)
            MarkProblems index, path
        End If
        If Len(wrong) > 0 Then EditorStatus "The .vb6lint file has a line without sense: " & wrong
    End If
    tmrLint.Interval = 1
    If Len(lintQueue) > 0 Then Exit Sub
    tmrLint.Enabled = False
    ShowProblems
End Sub

Private Sub MarkProblems(ByVal index As Long, ByVal path As String)
    Dim i As Long
    codeViews(index).ClearMarks
    For i = 0 To ProblemCount - 1
        If LCase$(Problems(i).Path) = LCase$(path) Then
            codeViews(index).AddMark Problems(i).Line, Problems(i).Column, _
                                     Problems(i).Length, ProblemColor(Problems(i).Severity)
        End If
    Next i
    codeViews(index).Refresh True
End Sub

' The list, in the order of the project's files.
Private Sub ShowProblems()
    Dim i As Long, k As Long, item As MSComctlLib.ListItem, serious As Long
    lvwProblems.ListItems.Clear
    For k = 0 To fileCount
        For i = 0 To ProblemCount - 1
            If ProblemPlace(Problems(i).Path) = k Then
                If lvwProblems.ListItems.Count < 500 Then
                    Set item = lvwProblems.ListItems.Add(, "p" & CStr(i), Problems(i).Message)
                    item.SubItems(1) = FileTitle(Problems(i).Path)
                    item.SubItems(2) = CStr(Problems(i).Line)
                    item.SubItems(3) = Problems(i).Rule
                    item.ForeColor = IIf(Problems(i).Severity = LintError, &HC0&, &H80000008)
                End If
                If Problems(i).Severity >= LintWarning Then serious = serious + 1
            End If
        Next i
    Next k
    docks.SetTitle "problems", "Problems" & _
        IIf(ProblemCount > 0, " (" & CStr(ProblemCount) & ")", "")
    lvwProblems.Tag = CStr(ProblemCount) & " problems, " & CStr(serious) & " serious"
End Sub

' The place of a file in the project; behind the others when it is not in it.
Private Function ProblemPlace(ByVal path As String) As Long
    Dim i As Long
    ProblemPlace = fileCount
    For i = 0 To fileCount - 1
        If LCase$(files(i)) = LCase$(path) Then ProblemPlace = i: Exit Function
    Next i
End Function

Private Sub lvwProblems_DblClick()
    If lvwProblems.ListItems.Count = 0 Then Exit Sub
    If lvwProblems.SelectedItem Is Nothing Then Exit Sub
    GoToProblem CLng(Mid$(lvwProblems.SelectedItem.Key, 2))
End Sub

Private Sub lvwProblems_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then lvwProblems_DblClick
End Sub

Private Sub GoToProblem(ByVal index As Long)
    Dim place As SourceProblem, start As Long, i As Long
    If index >= ProblemCount Then Exit Sub
    place = Problems(index)
    LoadDocument place.Path
    If LCase$(activePath) <> LCase$(place.Path) Then Exit Sub
    If designing Then ShowView False
    start = 1
    For i = 2 To place.Line
        start = InStr(start, sourceBox.Text, vbLf)
        If start = 0 Then Exit Sub
        start = start + 1
    Next i
    sourceBox.SelStart = start + place.Column - 2
    sourceBox.SelLength = place.Length
    FocusDocument
End Sub

Private Sub mnuCheckCode_Click()
    Dim i As Long
    checkCode = Not checkCode
    KeepEditorSetting "Lint", "Enabled", IIf(checkCode, "1", "0")
    If checkCode Then
        LintProject
        For i = 1 To documentCount
            If IsOpen(i) Then QueueLint PathOf(i)
        Next i
    Else
        tmrLint.Enabled = False
        lintQueue = ""
        ForgetProblems
        For i = 1 To documentCount
            codeViews(i).ClearMarks
            codeViews(i).Refresh True
        Next i
        ShowProblems
    End If
    SyncCommands
End Sub

' ---- Git, for those who want it: the panel Source Control.

Private Sub mnuUseGit_Click()
    mnuUseGit.Checked = Not mnuUseGit.Checked
    KeepEditorSetting "Git", "Enabled", IIf(mnuUseGit.Checked, "1", "0")
    ShowGitChoice
    If mnuUseGit.Checked And Not git.Available Then
        EditorStatus "There is no git.exe on this PC."
    ElseIf docks.IsShown("git") <> mnuUseGit.Checked Then
        TogglePane 7
    End If
    ArrangeEditor
End Sub

Private Sub ShowGitChoice()
    mnuGitPane.Visible = mnuUseGit.Checked
    mnuGitPane.Enabled = mnuUseGit.Checked And git.Available
    docks.SetAvailable "git", mnuGitPane.Enabled
End Sub

' The state of the repository: its branches and the files that changed.
Private Sub RefreshGit()
    Dim i As Long, item As MSComctlLib.ListItem, before As String, some As Boolean
    If git.Running Then Exit Sub
    If lvwGit.ListItems.Count > 0 Then
        If Not lvwGit.SelectedItem Is Nothing Then before = lvwGit.SelectedItem.Text
    End If
    settingGit = True
    cboGitBranch.Clear
    lvwGit.ListItems.Clear
    some = Len(git.Root) > 0
    If some Then some = git.ReadBranches()
    If some Then
        For i = 0 To git.BranchCount - 1
            cboGitBranch.AddItem git.BranchName(i)
        Next i
        some = git.ReadStatus()
    End If
    If some Then
        If git.Unborn Then cboGitBranch.AddItem git.Branch
        For i = 0 To cboGitBranch.ListCount - 1
            If cboGitBranch.List(i) = git.Branch Then cboGitBranch.ListIndex = i
        Next i
        For i = 0 To git.FileCount - 1
            Set item = lvwGit.ListItems.Add(, "g" & CStr(i), git.FilePath(i))
            item.SubItems(1) = ChangeName(i)
            If git.FileStaged(i) <> " " And git.FileStaged(i) <> "U" Then
                item.SubItems(2) = IIf(git.FileChanged(i) = " ", "Yes", "Partly")
            End If
            If item.Text = before Then Set lvwGit.SelectedItem = item
        Next i
        lvwGit.Tag = CStr(git.FileCount) & " changed"
        cmdGitPush.Caption = "Push" & IIf(git.Ahead > 0, " (" & CStr(git.Ahead) & ")", "")
        docks.SetTitle "git", "Source Control"
    Else
        lvwGit.Tag = "no repository"
        docks.SetTitle "git", "No repository"
    End If
    settingGit = False
    SyncGit
End Sub

Private Function ChangeName(ByVal index As Long) As String
    Dim letter As String
    letter = git.FileChanged(index)
    If letter = " " Then letter = git.FileStaged(index)
    Select Case letter
    Case "M": ChangeName = "Changed"
    Case "A", "?": ChangeName = "New"
    Case "D": ChangeName = "Deleted"
    Case "R": ChangeName = "Renamed"
    Case "C": ChangeName = "Copied"
    Case "U": ChangeName = "Conflict"
    Case Else: ChangeName = letter
    End Select
End Function

' The place of the selected file in `git`, or -1.
Private Function ChosenChange() As Long
    ChosenChange = -1
    If lvwGit.ListItems.Count = 0 Then Exit Function
    If lvwGit.SelectedItem Is Nothing Then Exit Function
    ChosenChange = CLng(Mid$(lvwGit.SelectedItem.Key, 2))
End Function

Private Sub SyncGit()
    Dim some As Boolean, chosen As Long, free As Boolean
    free = Len(gitTask) = 0
    some = Len(git.Root) > 0 And free
    chosen = ChosenChange()
    cboGitBranch.Enabled = some
    lvwGit.Enabled = free
    txtGitMessage.Enabled = some
    cmdGitCommit.Enabled = some
    cmdGitPush.Enabled = some And Not git.Unborn
    cmdGitStage.Enabled = False
    cmdGitUnstage.Enabled = False
    If some And chosen >= 0 Then
        cmdGitStage.Enabled = git.FileChanged(chosen) <> " "
        cmdGitUnstage.Enabled = git.FileStaged(chosen) <> " "
    End If
    cmdGitDiff.Enabled = some And chosen >= 0
    mnuGitRefresh.Enabled = free
    mnuGitStageAll.Enabled = some And lvwGit.ListItems.Count > 0
    mnuGitDiscard.Enabled = False
    If cmdGitStage.Enabled Then mnuGitDiscard.Enabled = git.FileChanged(chosen) <> "?"
    mnuGitFetch.Enabled = some
    mnuGitPull.Enabled = some
    mnuGitPush.Enabled = cmdGitPush.Enabled
    mnuGitBranch.Enabled = some
    mnuGitHistory.Enabled = some And Not git.Unborn
    mnuGitFileHistory.Enabled = mnuGitHistory.Enabled And chosen >= 0
    mnuGitCreate.Enabled = Len(git.Root) = 0 And Len(workspacePath) > 0
End Sub

Private Sub lvwGit_ItemClick(ByVal Item As MSComctlLib.ListItem)
    SyncGit
End Sub

' A double click opens the file.
Private Sub lvwGit_DblClick()
    Dim path As String
    If ChosenChange() < 0 Then Exit Sub
    path = git.Root & "\" & git.FilePath(ChosenChange())
    If FileExists(path) And (IsSource(path) Or IsBinary(path)) Then LoadDocument path
End Sub

Private Sub cmdGitMore_Click()
    PopupMenu mnuGit
End Sub

' What git did, or why it did not; then the list again.
Private Sub AfterGit(ByVal done As Boolean, ByVal what As String)
    EditorStatus IIf(done, what, "Git: " & git.ErrorText)
    RefreshGit
End Sub

Private Sub cmdGitStage_Click()
    Dim path As String
    If ChosenChange() < 0 Then Exit Sub
    If Not SaveAll() Then Exit Sub
    path = git.FilePath(ChosenChange())
    AfterGit git.Stage(path), "Staged " & path & "."
End Sub

Private Sub cmdGitUnstage_Click()
    Dim path As String
    If ChosenChange() < 0 Then Exit Sub
    path = git.FilePath(ChosenChange())
    AfterGit git.Unstage(path), "Unstaged " & path & "."
End Sub

Private Sub mnuGitStageAll_Click()
    If Not SaveAll() Then Exit Sub
    AfterGit git.StageAll(), "Staged every change."
End Sub

Private Sub mnuGitDiscard_Click()
    Dim path As String
    If ChosenChange() < 0 Then Exit Sub
    path = git.FilePath(ChosenChange())
    If MsgBox("Discard the changes in " & path & "? They cannot be brought back.", _
              vbYesNo Or vbExclamation Or vbDefaultButton2, "WFC Editor") <> vbYes Then Exit Sub
    AfterGit git.Discard(path), "Discarded the changes in " & path & "."
    ReloadOpenFiles
End Sub

' After git changed files: their new text, where the user has written nothing.
Private Sub ReloadOpenFiles()
    Dim i As Long, text As String, before As Long
    SyncSource
    before = current
    For i = 1 To documentCount
        If IsOpen(i) Then
            borrowing = True
            UseDocument i
            borrowing = False
            If documentText = savedText And ReadFileText(activePath, text) Then
                If text <> savedText Then
                    savedText = text
                    documentText = text
                    ForgetUndo
                    If Not designing Then ShowSource
                    QueueLint activePath
                End If
            End If
            borrowing = True
            UseDocument before
            borrowing = False
        End If
    Next i
    If designing Then RefreshLayouts
    LoadFileList
    FillParts
    SelectFileInList
    ShowTitle
End Sub

Private Sub cmdGitDiff_Click()
    Dim path As String, text As String, i As Long
    i = ChosenChange()
    If i < 0 Then Exit Sub
    path = git.FilePath(i)
    If git.FileChanged(i) = "?" Then
        If Not ReadFileText(git.Root & "\" & path, text) Then text = "This is a new folder."
        text = "New file, not staged." & vbCrLf & vbCrLf & text
    Else
        If git.FileStaged(i) <> " " Then
            text = "Staged for the next commit:" & vbLf & vbLf & git.Diff(path, True) & vbLf
        End If
        If git.FileChanged(i) <> " " Then text = text & git.Diff(path)
        If Len(text) = 0 Then text = git.ErrorText
    End If
    frmText.ShowText "Changes - " & path, text, Me
End Sub

Private Sub cmdGitCommit_Click()
    Dim i As Long, staged As Long
    If Len(Trim$(Replace(txtGitMessage.Text, vbCrLf, ""))) = 0 Then
        EditorStatus "Write what the commit is about."
        Exit Sub
    End If
    If Not SaveAll() Then Exit Sub
    RefreshGit
    For i = 0 To git.FileCount - 1
        If git.FileStaged(i) <> " " Then staged = staged + 1
    Next i
    If staged = 0 Then
        If git.FileCount = 0 Then EditorStatus "Nothing has changed since the last commit.": Exit Sub
        If MsgBox("Nothing is staged. Commit all " & CStr(git.FileCount) & " changed files?", _
                  vbYesNo Or vbQuestion, "WFC Editor") <> vbYes Then Exit Sub
        If Not git.StageAll() Then AfterGit False, "": Exit Sub
    End If
    git.Background = True
    StartGit git.Commit(txtGitMessage.Text), "Commit"
End Sub

Private Sub cmdGitPush_Click()
    git.Background = True
    StartGit git.Push(), "Push"
End Sub

Private Sub mnuGitPush_Click()
    cmdGitPush_Click
End Sub

Private Sub mnuGitPull_Click()
    If Not SaveAll() Then Exit Sub
    git.Background = True
    StartGit git.Pull(), "Pull"
End Sub

Private Sub mnuGitFetch_Click()
    git.Background = True
    StartGit git.Fetch(), "Fetch"
End Sub

' These may take long (hooks, the network), so the editor goes on meanwhile.
Private Sub StartGit(ByVal started As Boolean, ByVal task As String)
    git.Background = False
    If Not started Then AfterGit False, "": Exit Sub
    gitTask = task
    EditorStatus task & "..."
    SyncGit
    tmrGit.Enabled = True
End Sub

Private Sub tmrGit_Timer()
    Dim task As String
    If git.Running Then Exit Sub
    tmrGit.Enabled = False
    task = gitTask
    gitTask = ""
    If git.Succeeded And task = "Commit" Then txtGitMessage.Text = ""
    AfterGit git.Succeeded, task & " done."
    If task = "Pull" Then ReloadOpenFiles
End Sub

Private Sub cboGitBranch_Click()
    Dim name As String
    If settingGit Or cboGitBranch.ListIndex < 0 Then Exit Sub
    name = cboGitBranch.Text
    If name = git.Branch Or Not SaveAll() Then Exit Sub
    AfterGit git.SwitchBranch(name), "On branch " & name & "."
    ReloadOpenFiles
End Sub

Private Sub mnuGitBranch_Click()
    Dim name As String
    name = Trim$(InputBox("The name of the new branch:", "New Branch"))
    If Len(name) > 0 Then AfterGit git.CreateBranch(name), "On the new branch " & name & "."
End Sub

Private Sub mnuGitRefresh_Click()
    Call git.OpenFolder(FolderOf(workspacePath))
    RefreshGit
End Sub

Private Sub mnuGitCreate_Click()
    AfterGit git.CreateRepository(FolderOf(workspacePath)), _
             "Created a repository for " & FileTitle(workspacePath) & "."
End Sub

Private Sub mnuGitHistory_Click()
    ShowHistory ""
End Sub

Private Sub mnuGitFileHistory_Click()
    If ChosenChange() >= 0 Then ShowHistory git.FilePath(ChosenChange())
End Sub

Private Sub ShowHistory(ByVal path As String)
    Dim i As Long, text As String
    If Not git.ReadLog(200, path) Then AfterGit False, "": Exit Sub
    For i = 0 To git.LogCount - 1
        text = text & git.LogHash(i) & "  " & git.LogDate(i) & "  " & git.LogAuthor(i) & _
            vbCrLf & "    " & git.LogSubject(i) & vbCrLf
    Next i
    frmText.ShowText "History" & IIf(Len(path) > 0, " - " & path, ""), text, Me
End Sub

Private Sub CommitLayout(ByVal changed As String)
    If changed = documentText Then Exit Sub
    FollowDocument documentText, changed
    undoLists(current).Add documentText
    If undoLists(current).Count > 50 Then undoLists(current).Remove 1
    documentText = changed
    ShowView True
    EditorStatus "Layout changed. Save to write the form file."
End Sub

' The compiler and debugger: the one chosen in Tools > Options, or the wfc.exe
' that belongs to this editor.
Private Function Compiler() As String
    Compiler = ResolveCompiler(EditorSetting("Tools", "Wfc", ""))
    If Len(Compiler) = 0 Then
        EditorStatus "Cannot find wfc.exe. Choose it in Tools > Options."
        Call MsgBox("WFC was not found. Running, building and debugging a project, and the shells, " & _
            "need it." & vbCrLf & vbCrLf & "Get it from https://github.com/Thewafflication/wfc, or choose " & _
            "its wfc.exe in Tools > Options.", vbExclamation, "WFC Editor")
    End If
End Function

Private Sub mnuOptions_Click()
    frmOptions.Show vbModal, Me
    If frmOptions.Accepted Then
        EditorStatus "The editor uses " & frmOptions.Chosen & "."
    End If
    Unload frmOptions
End Sub

Private Sub mnuRemote_Click()
    If Len(toolMode) > 0 Then Exit Sub
    Load frmRemote
    frmRemote.ShowFor runTarget
    frmRemote.Show vbModal, Me
    If frmRemote.Accepted Then
        If DebugsRemotely() Then
            EditorStatus "Debug starts programs on " & EditorSetting("Remote", "Address", "") & "."
        Else
            EditorStatus "Debug starts programs on this machine."
        End If
    End If
    Unload frmRemote
    SyncCommands
End Sub

Private Function DebugsRemotely() As Boolean
    DebugsRemotely = EditorNumber("Remote", "On", 0) = 1 And _
                     Len(EditorSetting("Remote", "Address", "")) > 0
End Function

' What wfc gets to debug the project: here, or on the machine that Debug > On
' Another Machine names. The debugger's commands and answers are the same.
Private Function DebugArguments() As String
    Dim token As String, parts() As String, i As Long
    If Not DebugsRemotely() Then
        DebugArguments = Arg(runTarget) & " --interpret --debug --gui"
        Exit Function
    End If
    DebugArguments = "debug --connect " & Arg(EditorSetting("Remote", "Address", "")) & " --gui"
    token = EditorSetting("Remote", "Token", "")
    If Len(token) > 0 Then DebugArguments = DebugArguments & " --token-file " & Arg(token)
    parts = Split(EditorSetting("RemoteFiles", LCase$(runTarget), ""), ";")
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(parts(i))) > 0 Then
            ' (A backslash before the closing quote would quote that.)
            If Right$(Trim$(parts(i)), 1) = "\" Then parts(i) = Left$(Trim$(parts(i)), Len(Trim$(parts(i))) - 1)
            DebugArguments = DebugArguments & " --send " & Arg(Trim$(parts(i)))
        End If
    Next i
    DebugArguments = DebugArguments & " " & Arg(runTarget)
End Function

Private Function Arg(ByVal value As String) As String
    Arg = """" & value & """"
End Function

Private Function ToolForTarget() As String
    If Len(runTarget) = 0 Then Exit Function
    If Not SaveAll() Then Exit Function
    ToolForTarget = Compiler()
End Function

' Starts wfc with `arguments` in the project's folder; its output streams to
' the console until it ends (tmrBuild). `mode` is run, build or debug.
Private Function StartTool(ByVal mode As String, ByVal arguments As String) As Boolean
    Dim tool As String, inputPath As String
    If Len(toolMode) > 0 Then Exit Function
    tool = ToolForTarget()
    If Len(tool) = 0 Then Exit Function
    inputPath = "NUL"
    If mode = "debug" Then
        toolPipe = OpenEditorPipe(inputPath)
        If toolPipe = 0 Then
            EditorStatus "Could not open a pipe to the WFC debugger."
            Exit Function
        End If
    End If
    If Not LaunchEditorTool(tool, arguments, FolderOf(runTarget), inputPath, _
                            toolLog, toolProcess, toolId) Then
        CloseEditorHandle toolPipe
        toolPipe = 0
        EditorStatus "Could not start " & tool & "."
        Exit Function
    End If
    toolMode = mode
    toolOffset = 0
    toolStopping = False
    buildWarned = False
    debugPaused = False
    debugTail = ""
    debugQueue = ""
    heldReply = ""
    docks.SetOpen "console", True
    SyncCommands
    tmrBuild.Enabled = True
    StartTool = True
End Function

Private Sub RunProject()
    If Len(runTarget) = 0 Or Len(toolMode) > 0 Then Exit Sub
    If StartTool("run", Arg(runTarget) & " --gui") Then
        EditorStatus "Running " & FileTitle(runTarget) & "..."
    End If
End Sub

Private Sub BuildProject()
    If Len(runTarget) = 0 Or Len(toolMode) > 0 Then Exit Sub
    buildOutput = BuildTarget()
    If StartTool("build", "--build " & Arg(runTarget) & " -o " & Arg(buildOutput)) Then
        EditorStatus "Building " & FileTitle(runTarget) & "..."
    End If
End Sub

' Build writes the program where VB6's Make puts it, without asking: the
' project's ExeName32 (beside the project), or the project's own name.
Private Function BuildTarget() As String
    Dim entries() As KeyEntry, n As Long, i As Long, name As String
    name = Left$(FileTitle(runTarget), Len(FileTitle(runTarget)) - 4) & ".exe"
    If ExtensionOf(runTarget) = "vbp" Then
        n = ReadKeyFile(runTarget, entries)
        For i = 0 To n - 1
            If LCase$(entries(i).Key) = "exename32" Then
                If Len(Unquote(entries(i).Value)) > 0 Then name = Unquote(entries(i).Value)
            End If
        Next i
    End If
    BuildTarget = FullEditorPath(ResolvePath(FolderOf(runTarget), name))
End Function

' Debug (F5): starts the program under the WFC debugger with the
' breakpoints set, or continues it from a break.
Private Sub DebugProject()
    If toolMode = "debug" Then
        If debugPaused Then
            If Len(runToLine) > 0 Then SendDebugger "tbreak " & runToLine
            SendDebugger "continue"
        End If
        runToLine = ""
        Exit Sub
    End If
    If Len(runTarget) = 0 Or Len(toolMode) > 0 Then runToLine = "": Exit Sub
    If Not StartTool("debug", DebugArguments()) Then
        runToLine = ""
        Exit Sub
    End If
    If DebugsRemotely() Then
        EditorStatus "Debugging " & FileTitle(runTarget) & " on " & _
                     EditorSetting("Remote", "Address", "") & "..."
    Else
        EditorStatus "Debugging " & FileTitle(runTarget) & "..."
    End If
    SendBreakpoints
    If Len(runToLine) > 0 Then SendDebugger "tbreak " & runToLine
    runToLine = ""
    SendDebugger "run"
End Sub

' Sends a command to the debugger. Commands that resume the program leave
' break mode; they wait in a queue until the debugger has opened its pipe.
Private Sub SendDebugger(ByVal command As String)
    If toolMode <> "debug" Then Exit Sub
    Select Case LCase$(command)
    Case "continue", "next", "step", "finish", "run"
        debugPaused = False
        SyncCommands
    End Select
    debugQueue = debugQueue & command & vbLf
    FlushDebugger
End Sub

Private Sub FlushDebugger()
    Dim lineEnd As Long
    Do While Len(debugQueue) > 0
        lineEnd = InStr(debugQueue, vbLf)
        If Not SendEditorPipe(toolPipe, Left$(debugQueue, lineEnd - 1)) Then Exit Sub
        debugQueue = Mid$(debugQueue, lineEnd + 1)
    Loop
End Sub

' End: stops the running program, as VB6's End button does.
Private Sub EndProgram()
    If toolMode <> "run" And toolMode <> "debug" Then Exit Sub
    If toolStopping Then Exit Sub
    toolStopping = True
    StopEditorTool toolId
    EditorStatus "Ending " & FileTitle(runTarget) & "..."
End Sub

Private Sub mnuEnd_Click()
    EndProgram
End Sub

Private Sub mnuStepInto_Click()
    If debugPaused Then SendDebugger "step"
End Sub

Private Sub mnuStepOver_Click()
    If debugPaused Then SendDebugger "next"
End Sub

Private Sub mnuStepOut_Click()
    If debugPaused Then SendDebugger "finish"
End Sub

Private Sub mnuBreakpoint_Click()
    ToggleBreakpoint
End Sub

Private Sub mnuDebugEnd_Click()
    EndProgram
End Sub

Private Sub mnuClearBreakpoints_Click()
    If BreakpointCount() = 0 Then Exit Sub
    ForgetBreakpoints
    EditorStatus "Cleared all breakpoints."
    SendDebugger "delete"
    SyncCommands
    DrawMargin False
End Sub

' Run To Cursor: starts or continues the program up to the caret's line.
Private Sub mnuRunToCursor_Click()
    If Len(activePath) = 0 Or designing Then Exit Sub
    If toolMode = "debug" And Not debugPaused Then Exit Sub
    runToLine = FileTitle(activePath) & ":" & CStr(CaretLine())
    DebugProject
End Sub

Private Sub mnuShowNext_Click()
    If debugPaused Then ShowBreak
End Sub

Private Sub mnuLineNumbers_Click()
    lineNumbers = Not lineNumbers
    KeepEditorSetting "View", "LineNumbers", IIf(lineNumbers, "1", "0")
    SyncCommands
    ArrangeEditor
End Sub

' The line of the source caret, counted from 1.
Private Function CaretLine() As Long
    Dim before As String, at As Long
    before = Left$(sourceBox.Text, sourceBox.SelStart)
    CaretLine = 1
    at = InStr(before, vbLf)
    Do While at > 0
        CaretLine = CaretLine + 1
        at = InStr(at + 1, before, vbLf)
    Loop
End Function

' Toggle Breakpoint (F9) on the line of the caret.
Private Sub ToggleBreakpoint()
    If Len(activePath) = 0 Or designing Then
        EditorStatus "Open a source file to set a breakpoint."
        Exit Sub
    End If
    ToggleBreakpointAt CaretLine()
End Sub

Private Sub ToggleBreakpointAt(ByVal line As Long)
    Dim where As String, found As Long
    where = FileTitle(activePath) & ":" & CStr(line)
    found = FindBreakpoint(FileTitle(activePath), line)
    If found < 0 Then
        AddBreakpoint FileTitle(activePath), line
        sourceKnown = sourceBox.Text
        EditorStatus "Breakpoint set at " & where & "."
        SendDebugger "break " & where
    Else
        RemoveBreakpoint found
        EditorStatus "Breakpoint cleared at " & where & "."
        SendDebugger "delete"
        SendBreakpoints
    End If
    SyncCommands
    DrawMargin False
End Sub

Private Sub SendBreakpoints()
    Dim i As Long
    For i = 0 To BreakpointCount() - 1
        SendDebugger "break " & BreakpointPlace(i)
    Next i
End Sub

' The source and, left of it, the margin with the line numbers.
Private Sub PlaceSource(ByVal x As Long, ByVal y As Long, _
                        ByVal width As Long, ByVal height As Long)
    Dim side As Long
    If lineNumbers And Not designing And Len(activePath) > 0 Then
        side = MarginWidth()
        If side > width \ 2 Then side = 0
    End If
    If side > 0 Then marginBox.Move x, y, side, height
    sourceBox.Move x + side, y, width - side, height
    marginBox.Visible = side > 0
    If side > 0 Then DrawMargin True
    ShowColors current
    tmrMargin.Enabled = True
End Sub

' The source of an open file in colors, and the line where the program stands.
Private Sub ShowColors(ByVal index As Long)
    Dim standing As Long
    If index < 1 Then Exit Sub
    If debugPaused And LCase$(FileTitle(PathOf(index))) = LCase$(debugFile) Then
        standing = debugLine
    End If
    codeViews(index).StandingLine = standing
    codeViews(index).Refresh False
End Sub

Private Function PathOf(ByVal index As Long) As String
    PathOf = IIf(index = current, activePath, documents(index).Path)
End Function

Private Sub CloseCodeViews()
    Dim i As Long
    tmrMargin.Enabled = False
    For i = 1 To documentCount
        codeViews(i).Shutdown
    Next i
End Sub

Private Sub mnuSyntaxColors_Click()
    Dim i As Long
    syntaxColors = Not syntaxColors
    KeepEditorSetting "View", "SyntaxColors", IIf(syntaxColors, "1", "0")
    For i = 1 To documentCount
        codeViews(i).Colored = syntaxColors
    Next i
    SyncCommands
End Sub

' Room for the marker and at least three digits, in twips.
Private Function MarginWidth() As Long
    Dim digits As Long
    digits = Len(CStr(SourceLineCount(sourceBox.hwnd)))
    If digits < 3 Then digits = 3
    MarginWidth = (marginBox.TextWidth(String$(digits, "0")) + _
                   marginBox.TextHeight("0") + 8) * Screen.TwipsPerPixelX
End Function

' Draws the numbers of the lines in view, the breakpoints, and an arrow at
' the line where the program stands. The text box says where its lines are,
' so the margin follows scrolling, edits and the font. Unless `always`, it
' draws only when something changed.
Private Sub DrawMargin(ByVal always As Boolean)
    Dim first As Long, count As Long, top As Long, step As Long, bottom As Long
    Dim row As Long, y As Long, i As Long, state As String, name As String
    Dim current As Long, digit As String, r As Long, middle As Long
    If Not marginBox.Visible Then Exit Sub
    SourceView sourceBox.hwnd, marginBox.hwnd, first, count, top, step, bottom
    If step <= 0 Then step = marginBox.TextHeight("0")
    If step <= 0 Then Exit Sub
    name = FileTitle(activePath)
    If debugPaused And LCase$(name) = LCase$(debugFile) Then current = debugLine
    state = name & "|" & first & "|" & count & "|" & top & "|" & step & "|" & _
            bottom & "|" & current
    For i = 0 To BreakpointCount() - 1
        state = state & "|" & BreakpointPlace(i)
    Next i
    If state = marginShown And Not always Then Exit Sub
    marginShown = state
    If Abs(marginBox.Width - MarginWidth()) >= Screen.TwipsPerPixelX Then
        PlaceSource 0, marginBox.Top, marginBox.Width + sourceBox.Width, sourceBox.Height
        Exit Sub
    End If
    marginBox.Cls
    row = first
    y = top
    r = step \ 3
    Do While row <= count And y < bottom
        digit = CStr(row)
        marginBox.CurrentX = marginBox.ScaleWidth - marginBox.TextWidth(digit) - 4
        marginBox.CurrentY = y
        marginBox.Print digit;
        middle = y + step \ 2
        If FindBreakpoint(name, row) >= 0 Then
            marginBox.FillStyle = 0
            marginBox.FillColor = &H2020C0
            marginBox.Circle (r + 4, middle), r + 1, &H2020C0
        End If
        If row = current Then DrawArrow 5, middle, r - 1
        row = row + 1
        y = y + step
    Loop
End Sub

' The yellow arrow of break mode, as in VB6's margin.
Private Sub DrawArrow(ByVal x As Long, ByVal middle As Long, ByVal r As Long)
    Dim i As Long, half As Long
    half = r \ 2
    If half < 1 Then half = 1
    marginBox.Line (x, middle - half)-(x + r, middle + half), &H40D0F0, BF
    For i = 0 To r
        marginBox.Line (x + r + i, middle - r + i)-(x + r + i, middle + r - i + 1), _
                       &H40D0F0
    Next i
End Sub

Private Sub tmrMargin_Timer()
    Dim i As Long, before As Long, some As Boolean
    If borrowing Then Exit Sub
    before = current
    borrowing = True
    For i = 1 To documentCount
        If IsOpen(i) And txtSource(i).Visible And docks.IsShown(DocumentKey(i)) Then
            UseDocument i
            DrawMargin False
            ShowColors i
            some = True
        End If
    Next i
    UseDocument before
    borrowing = False
    If Not some Then tmrMargin.Enabled = False
End Sub

Private Sub picMargin_MouseDown(Index As Integer, Button As Integer, Shift As Integer, _
                                X As Single, Y As Single)
    Dim first As Long, count As Long, top As Long, step As Long, bottom As Long
    marginLine = 0
    ActivateDocument Index
    If Button <> 1 Then Exit Sub
    SourceView sourceBox.hwnd, marginBox.hwnd, first, count, top, step, bottom
    If step <= 0 Then step = marginBox.TextHeight("0")
    If Y < top Or step <= 0 Then Exit Sub
    marginLine = first + Int((Y - top) / step)
    If marginLine > count Then marginLine = 0
End Sub

Private Sub picMargin_DblClick(Index As Integer)
    If marginLine > 0 Then ToggleBreakpointAt marginLine
End Sub

' ---- Shells: tabs of the console beside its output, one for each shell the
' user opens.

Private Sub PrepareShells()
    Dim i As Long, some As Boolean
    settingShells = True
    tabConsole.Tabs.Clear
    tabConsole.Tabs.Add , "output", "Output"
    settingShells = False
    some = ShellCount() > 0
    For i = 0 To ShellCount() - 1
        If i > 0 Then Load mnuShell(i)
        mnuShell(i).Caption = ShellName(i)
    Next i
    tabConsole.Visible = some
    cmdShellNew.Visible = some
    cmdShellClose.Visible = some
    mnuShells.Visible = some
    mnuShellClose.Visible = some
    mnuShellSeparator.Visible = some
    SyncShellCommands
End Sub

Private Sub SyncShellCommands()
    cmdShellClose.Enabled = frontShell >= 0
    mnuShellClose.Enabled = frontShell >= 0
End Sub

Private Sub mnuShell_Click(Index As Integer)
    OpenShell Index
End Sub

Private Sub cmdShellNew_Click()
    PopupMenu mnuShells
End Sub

Private Sub cmdShellClose_Click()
    If frontShell >= 0 Then CloseShell frontShell
End Sub

Private Sub mnuShellClose_Click()
    If frontShell >= 0 Then CloseShell frontShell
End Sub

Private Sub OpenShell(ByVal index As Long)
    Dim tool As String, folder As String, shell As WfcTerminal
    If index >= ShellCount() Then Exit Sub
    tool = Compiler()
    If Len(tool) = 0 Then Exit Sub
    folder = FolderOf(workspacePath)
    If Len(folder) = 0 Then folder = Environ$("USERPROFILE")
    Set shell = New WfcTerminal
    If Not shell.Start(tool, ShellName(index), ShellCommand(index), folder, 80, 12) Then
        EditorStatus "Could not start " & ShellName(index) & "."
        Exit Sub
    End If
    ReDim Preserve shells(0 To openShells)
    Set shells(openShells) = shell
    openShells = openShells + 1
    settingShells = True
    tabConsole.Tabs.Add , , ShellName(index)
    settingShells = False
    ' The first shell gets a third of the window; the user sizes it from there.
    If openShells = 1 Then docks.Places.WantHeight "console", Me.ScaleHeight \ 3
    docks.SetOpen "console", True
    ShowShell openShells - 1
    tmrShells.Enabled = True
End Sub

' Brings a shell to the front, or the output (-1).
Private Sub ShowShell(ByVal index As Long)
    If frontShell >= 0 Then shells(frontShell).Detach
    frontShell = index
    picShell.Tag = ""
    settingShells = True
    Set tabConsole.SelectedItem = tabConsole.Tabs(index + 2)
    settingShells = False
    txtConsole.Visible = index < 0
    txtCommand.Visible = index < 0
    picShell.Visible = index >= 0
    vsbShell.Visible = index >= 0
    SizeConsole
    If index >= 0 Then
        shells(index).AttachTo picShell
        SyncShellScroll
        On Error Resume Next
        picShell.SetFocus
        On Error GoTo 0
    End If
    SyncShellCommands
End Sub

Private Sub CloseShell(ByVal index As Long)
    Dim i As Long, front As Long
    front = frontShell
    If front >= 0 Then shells(front).Detach
    frontShell = -1
    shells(index).Shutdown
    For i = index To openShells - 2
        Set shells(i) = shells(i + 1)
    Next i
    openShells = openShells - 1
    Set shells(openShells) = Nothing
    settingShells = True
    tabConsole.Tabs.Remove index + 2
    settingShells = False
    If front > index Or front >= openShells Then front = front - 1
    ShowShell front
    tmrShells.Enabled = openShells > 0
End Sub

Private Sub CloseAllShells()
    Dim i As Long
    tmrShells.Enabled = False
    frontShell = -1
    For i = 0 To openShells - 1
        shells(i).Shutdown
        Set shells(i) = Nothing
    Next i
    openShells = 0
End Sub

Private Sub tabConsole_Click()
    If settingShells Then Exit Sub
    If tabConsole.SelectedItem.Index - 2 <> frontShell Then
        ShowShell tabConsole.SelectedItem.Index - 2
    End If
End Sub

Private Sub tmrShells_Timer()
    Dim i As Long
    Do While i < openShells
        If shells(i).Poll() And i = frontShell Then
            SyncShellScroll
            ' (The tests wait for a prompt by this.)
            picShell.Tag = shells(i).BeforeCursor()
        End If
        If shells(i).Finished Then
            ' `exit` closes its tab.
            EditorStatus shells(i).Name & " ended."
            CloseShell i
        Else
            i = i + 1
        End If
    Loop
End Sub

Private Sub SyncShellScroll()
    Dim saved As Long
    If frontShell < 0 Then Exit Sub
    settingShells = True
    saved = shells(frontShell).SavedRows
    If vsbShell.Max <> saved Then vsbShell.Max = saved
    If vsbShell.Value <> saved - shells(frontShell).ScrolledBack Then
        vsbShell.Value = saved - shells(frontShell).ScrolledBack
    End If
    vsbShell.LargeChange = 10
    vsbShell.Enabled = saved > 0
    settingShells = False
End Sub

Private Sub vsbShell_Change()
    If settingShells Or frontShell < 0 Then Exit Sub
    shells(frontShell).ScrollBack vsbShell.Max - vsbShell.Value
End Sub

Private Sub vsbShell_Scroll()
    vsbShell_Change
End Sub

Private Sub picShell_GotFocus()
    If frontShell >= 0 Then shells(frontShell).SetFocus True
End Sub

Private Sub picShell_LostFocus()
    If frontShell >= 0 Then shells(frontShell).SetFocus False
End Sub

Private Sub picShell_KeyDown(KeyCode As Integer, Shift As Integer)
    If frontShell < 0 Then Exit Sub
    If shells(frontShell).KeyDown(KeyCode, Shift) Then
        KeyCode = 0
        SyncShellScroll
    End If
End Sub

Private Sub picShell_KeyPress(KeyAscii As Integer)
    If frontShell < 0 Then Exit Sub
    shells(frontShell).KeyPress KeyAscii
    KeyAscii = 0
    SyncShellScroll
End Sub

Private Sub picShell_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    picShell.SetFocus
    On Error GoTo 0
    If frontShell >= 0 Then shells(frontShell).MouseDown Button, CLng(X), CLng(Y)
End Sub

Private Sub picShell_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If frontShell >= 0 Then shells(frontShell).MouseMove Button, CLng(X), CLng(Y)
End Sub

Private Sub picShell_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If frontShell >= 0 Then shells(frontShell).MouseUp
End Sub

' ---- Watches: expressions whose values the debugger gives at each stop.

Private Sub SyncWatchCommands()
    Dim chosen As Boolean
    chosen = Len(ChosenWatch()) > 0
    mnuEditWatch.Enabled = chosen
    cmdWatchEdit.Enabled = chosen
    cmdWatchRemove.Enabled = chosen
    cmdWatchAdd.Caption = IIf(Len(watchEditing) > 0, "Change", "Add")
End Sub

' The key of the watch selected in the list.
Private Function ChosenWatch() As String
    If lvwWatch.ListItems.Count = 0 Then Exit Function
    If lvwWatch.SelectedItem Is Nothing Then Exit Function
    ChosenWatch = lvwWatch.SelectedItem.Key
End Function

' What Add Watch and Quick Watch start with: the selected text, or the name
' at the caret with the objects before it (`Me.Total`).
Private Function ExpressionAtCaret() As String
    Dim text As String, first As Long, last As Long
    If designing Or Len(activePath) = 0 Then Exit Function
    text = Trim$(sourceBox.SelText)
    If Len(text) > 0 Then
        If InStr(text, vbLf) = 0 Then ExpressionAtCaret = text
        Exit Function
    End If
    text = sourceBox.Text
    first = sourceBox.SelStart + 1
    last = first
    Do While first > 1
        If Not Mid$(text, first - 1, 1) Like "[A-Za-z0-9_.]" Then Exit Do
        first = first - 1
    Loop
    Do While last <= Len(text)
        If Not Mid$(text, last, 1) Like "[A-Za-z0-9_]" Then Exit Do
        last = last + 1
    Loop
    ExpressionAtCaret = Mid$(text, first, last - first)
End Function

Private Sub mnuAddWatch_Click()
    Dim expression As String
    expression = ExpressionAtCaret()
    docks.SetOpen "watch", True
    watchEditing = ""
    SyncWatchCommands
    txtWatch.Text = expression
    FocusWatchBox
End Sub

Private Sub mnuEditWatch_Click()
    If Len(ChosenWatch()) = 0 Then Exit Sub
    docks.SetOpen "watch", True
    watchEditing = ChosenWatch()
    txtWatch.Text = lvwWatch.ListItems(watchEditing).Text
    SyncWatchCommands
    FocusWatchBox
End Sub

Private Sub FocusWatchBox()
    On Error Resume Next
    txtWatch.SetFocus
    txtWatch.SelStart = 0
    txtWatch.SelLength = Len(txtWatch.Text)
End Sub

' Quick Watch: the value of the expression at the caret, in the console.
Private Sub mnuQuickWatch_Click()
    If Not debugPaused Then Exit Sub
    quickWatch = ExpressionAtCaret()
    If Len(quickWatch) = 0 Then
        EditorStatus "Select an expression or put the caret on a name."
    Else
        SendDebugger "evaluate quick " & quickWatch
    End If
End Sub

Private Sub cmdWatchAdd_Click()
    Dim expression As String, item As MSComctlLib.ListItem
    expression = Trim$(txtWatch.Text)
    If Len(expression) = 0 Then
        EditorStatus "Type an expression to watch."
        Exit Sub
    End If
    If Len(watchEditing) > 0 Then
        Set item = lvwWatch.ListItems(watchEditing)
        item.Text = expression
        watchEditing = ""
    Else
        watchSerial = watchSerial + 1
        Set item = lvwWatch.ListItems.Add(, "w" & CStr(watchSerial), expression)
    End If
    txtWatch.Text = ""
    ShowWatch item.Key, "", ""
    AskWatch item
    SyncWatchCommands
End Sub

Private Sub cmdWatchEdit_Click()
    mnuEditWatch_Click
End Sub

Private Sub cmdWatchRemove_Click()
    Dim key As String
    key = ChosenWatch()
    If Len(key) = 0 Then Exit Sub
    lvwWatch.ListItems.Remove key
    If key = watchEditing Then
        watchEditing = ""
        txtWatch.Text = ""
    End If
    SyncWatchCommands
    ShowWholeWatch
End Sub

Private Sub txtWatch_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        cmdWatchAdd_Click
    ElseIf KeyAscii = 27 Then
        KeyAscii = 0
        watchEditing = ""
        txtWatch.Text = ""
        SyncWatchCommands
    End If
End Sub

Private Sub lvwWatch_DblClick()
    mnuEditWatch_Click
End Sub

Private Sub lvwWatch_ItemClick(ByVal Item As MSComctlLib.ListItem)
    SyncWatchCommands
    ShowWholeWatch
End Sub

' The tooltip has the selected watch in full: a value may be wider than its
' column.
Private Sub ShowWholeWatch()
    Dim text As String, item As MSComctlLib.ListItem
    If Len(ChosenWatch()) > 0 Then
        Set item = lvwWatch.SelectedItem
        text = item.Text & " = " & item.SubItems(1)
        If Len(item.SubItems(2)) > 0 Then text = text & " (" & item.SubItems(2) & ")"
    End If
    If lvwWatch.ToolTipText <> text Then lvwWatch.ToolTipText = text
End Sub

Private Sub lvwWatch_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cmdWatchRemove_Click
End Sub

' Outside break mode there is nothing to evaluate in: VB6 says so too.
Private Sub AskWatch(ByVal item As MSComctlLib.ListItem)
    If debugPaused Then
        SendDebugger "evaluate " & item.Key & " " & item.Text
    ElseIf toolMode <> "debug" Then
        ShowWatch item.Key, "<Out of context>", "Empty"
    End If
End Sub

Private Sub AskWatches()
    Dim i As Long
    For i = 1 To lvwWatch.ListItems.Count
        AskWatch lvwWatch.ListItems(i)
    Next i
End Sub

Private Sub ShowWatch(ByVal key As String, ByVal value As String, ByVal kind As String)
    Dim i As Long, item As MSComctlLib.ListItem
    For i = 1 To lvwWatch.ListItems.Count
        If lvwWatch.ListItems(i).Key = key Then
            Set item = lvwWatch.ListItems(i)
            item.SubItems(1) = value
            item.SubItems(2) = kind
            item.ForeColor = IIf(kind = "Error", &HC0&, &H80000008)
            ShowWholeWatch
            Exit Sub
        End If
    Next i
End Sub

' An answer to `evaluate`: the watch's key, "=" and the type and value, or
' "!" and why the expression has no value.
Private Function TakeReply(ByVal text As String) As Boolean
    Dim parts() As String, value As String
    parts = Split(text, vbTab, 4)
    If UBound(parts) < 2 Then Exit Function
    If parts(1) = "=" And UBound(parts) = 3 Then
        If parts(0) = "quick" Then
            EditorStatus quickWatch & " = " & parts(3) & " (" & parts(2) & ")"
        Else
            ShowWatch parts(0), parts(3), parts(2)
        End If
    ElseIf parts(1) = "!" Then
        value = Mid$(text, Len(parts(0)) + 4)
        If parts(0) = "quick" Then
            EditorStatus quickWatch & ": " & value
        Else
            ShowWatch parts(0), "<" & value & ">", "Error"
        End If
    Else
        Exit Function
    End If
    TakeReply = True
End Function

' The debugger's output without its answers to `evaluate`, which begin with
' the character 30 and may come in pieces.
Private Function WithoutReplies(ByVal output As String) As String
    Dim at As Long, lineEnd As Long, text As String
    output = heldReply & output
    heldReply = ""
    at = InStr(output, Chr$(30))
    Do While at > 0
        WithoutReplies = WithoutReplies & Left$(output, at - 1)
        output = Mid$(output, at)
        lineEnd = InStr(output, vbLf)
        If lineEnd = 0 Then
            heldReply = output
            Exit Function
        End If
        text = Replace(Mid$(output, 2, lineEnd - 2), vbCr, "")
        If Not TakeReply(text) Then
            WithoutReplies = WithoutReplies & Left$(output, lineEnd)
        End If
        output = Mid$(output, lineEnd + 1)
        at = InStr(output, Chr$(30))
    Loop
    WithoutReplies = WithoutReplies & output
End Function

' A command typed in the console's command line goes to the debugger.
Private Sub txtCommand_KeyPress(KeyAscii As Integer)
    Dim command As String
    If KeyAscii <> 13 Then Exit Sub
    KeyAscii = 0
    command = Trim$(txtCommand.Text)
    txtCommand.Text = ""
    If Len(command) = 0 Then Exit Sub
    If toolMode <> "debug" Then
        EditorStatus "Start the program with Debug to use debugger commands."
        Exit Sub
    End If
    editorConsole.WriteLine "> " & command
    SendDebugger command
End Sub

' Reads the debugger's output a line at a time: a stop prints the line it
' stopped at ("12<tab>source"), after a "Name () at File.bas:12" header when
' the procedure changed, and then waits for a command.
Private Sub WatchDebugger(ByVal output As String)
    Dim lineEnd As Long, text As String, at As Long, number As String
    If toolMode <> "debug" Then Exit Sub
    debugTail = debugTail & Replace(output, vbCr, "")
    lineEnd = InStr(debugTail, vbLf)
    Do While lineEnd > 0
        text = Left$(debugTail, lineEnd - 1)
        debugTail = Mid$(debugTail, lineEnd + 1)
        at = InStr(text, " () at ")
        If at > 0 And Left$(text, 1) <> "#" Then
            number = Mid$(text, at + 7)
            at = InStrRev(number, ":")
            If at > 0 Then debugFile = Left$(number, at - 1)
        End If
        If Left$(text, 8) = """finish""" Then
            ' Step Out of the outermost procedure: VB6 runs on.
            debugQueue = debugQueue & "continue" & vbLf
        End If
        at = InStr(text, vbTab)
        If at > 1 Then
            number = Left$(text, at - 1)
            If IsNumeric(number) And InStr(number, " ") = 0 Then
                debugLine = CLng(number)
                debugPaused = True
            End If
        End If
        lineEnd = InStr(debugTail, vbLf)
    Loop
End Sub

' The source of the file the program stands in, as the VB6 IDE shows it.
Private Sub ShowDebugFile()
    Dim i As Long
    If LCase$(FileTitle(activePath)) <> LCase$(debugFile) Then
        For i = fileCount - 1 To 0 Step -1
            If LCase$(FileTitle(files(i))) = LCase$(debugFile) Then
                LoadDocument files(i)
                Exit For
            End If
        Next i
    ElseIf current > 0 Then
        ActivateDocument current
    End If
    If designing And LCase$(FileTitle(activePath)) = LCase$(debugFile) Then ShowView False
End Sub

' Break mode: the status bar names the line, and the source shows it
' selected.
Private Sub ShowBreak()
    Dim i As Long, start As Long
    ShowDebugFile
    EditorStatus "Paused at " & debugFile & ":" & CStr(debugLine) & "."
    If Len(activePath) = 0 Or designing Then Exit Sub
    If LCase$(FileTitle(activePath)) <> LCase$(debugFile) Then Exit Sub
    start = 1
    For i = 2 To debugLine
        start = InStr(start, sourceBox.Text, vbLf)
        If start = 0 Then Exit Sub
        start = start + 1
    Next i
    i = InStr(start, sourceBox.Text, vbCr)
    If i = 0 Then i = Len(sourceBox.Text) + 1
    sourceBox.SelStart = start - 1
    sourceBox.SelLength = i - start
End Sub

Private Sub tmrBuild_Timer()
    Dim output As String, state As Long, finished As Boolean, wasPaused As Boolean
    Dim mode As String, log As String
    If toolMode = "debug" Then FlushDebugger
    finished = EditorToolFinished(toolProcess, state)
    output = EditorLogChunk(toolLog, toolOffset)
    If toolMode = "debug" Then
        output = WithoutReplies(output)
        If finished Then output = output & heldReply
    End If
    If Len(output) > 0 Then
        editorConsole.Append output
        If InStr(output, "wfc: warning:") > 0 Then buildWarned = True
        wasPaused = debugPaused
        WatchDebugger output
        If debugPaused And Not wasPaused And Not finished Then
            SyncCommands
            ShowBreak
            AskWatches
        End If
    End If
    If Not finished Then Exit Sub
    mode = toolMode: log = toolLog
    CloseEditorHandle toolProcess
    CloseEditorHandle toolPipe
    toolProcess = 0: toolPipe = 0: toolId = 0
    toolMode = "": toolLog = ""
    debugPaused = False
    tmrBuild.Enabled = False
    SyncCommands
    DrawMargin False
    AskWatches
    If mode = "build" Then
        If state = 0 And FileExists(buildOutput) And buildWarned Then
            EditorStatus "Built " & buildOutput & " with warnings: see above."
        ElseIf state = 0 And FileExists(buildOutput) Then
            EditorStatus "Build succeeded: " & buildOutput
        Else
            EditorStatus "Build failed (exit " & CStr(state) & ")."
        End If
    ElseIf toolStopping Then
        EditorStatus "Ended " & FileTitle(runTarget) & "."
    ElseIf state = 0 Then
        EditorStatus FileTitle(runTarget) & " ended."
    Else
        EditorStatus FileTitle(runTarget) & " ended with exit code " & CStr(state) & "."
    End If
    toolStopping = False
    On Error Resume Next
    If FileExists(log) Then Kill log
End Sub
