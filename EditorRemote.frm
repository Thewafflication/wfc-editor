VERSION 5.00
Begin VB.Form frmRemote
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Debug On Another Machine"
   ClientHeight    =   3795
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7200
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3795
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkRemote
      Caption         =   "&Debug on another machine"
      Height          =   285
      Left            =   180
      TabIndex        =   0
      Top             =   150
      Width           =   6840
   End
   Begin VB.Label lblAddress
      Caption         =   "&Address and port"
      Height          =   255
      Left            =   180
      TabIndex        =   1
      Top             =   555
      Width           =   6840
   End
   Begin VB.TextBox txtAddress
      Height          =   330
      Left            =   180
      TabIndex        =   2
      Top             =   825
      Width           =   5700
   End
   Begin VB.Label lblToken
      Caption         =   "&Token file, when that machine asks for one"
      Height          =   255
      Left            =   180
      TabIndex        =   3
      Top             =   1275
      Width           =   6840
   End
   Begin VB.TextBox txtToken
      Height          =   330
      Left            =   180
      TabIndex        =   4
      Top             =   1545
      Width           =   5700
   End
   Begin VB.CommandButton cmdBrowse
      Caption         =   "&Browse..."
      Height          =   330
      Left            =   5970
      TabIndex        =   5
      Top             =   1545
      Width           =   1050
   End
   Begin VB.Label lblSend
      Caption         =   "&Files and folders to send with this project (separate them with ;)"
      Height          =   255
      Left            =   180
      TabIndex        =   6
      Top             =   1995
      Width           =   6840
   End
   Begin VB.TextBox txtSend
      Height          =   330
      Left            =   180
      TabIndex        =   7
      Top             =   2265
      Width           =   5700
   End
   Begin VB.Label lblHint
      Height          =   450
      Left            =   180
      TabIndex        =   8
      Top             =   2715
      Width           =   6840
   End
   Begin VB.CommandButton cmdOK
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4680
      TabIndex        =   9
      Top             =   3240
      Width           =   1125
   End
   Begin VB.CommandButton cmdCancel
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5895
      TabIndex        =   10
      Top             =   3240
      Width           =   1125
   End
End
Attribute VB_Name = "frmRemote"
Attribute VB_PredeclaredId = True
Option Explicit

' Debug > On Another Machine: where Start runs the program. The project's own
' files are sent by wfc; only what the program reads besides is named here.

Public Accepted As Boolean
Private project As String

Private Sub Form_Load()
    Accepted = False
    chkRemote.Value = EditorNumber("Remote", "On", 0)
    txtAddress.Text = EditorSetting("Remote", "Address", "127.0.0.1:4711")
    txtToken.Text = EditorSetting("Remote", "Token", "")
    ShowState
End Sub

Public Sub ShowFor(ByVal path As String)
    project = LCase$(path)
    txtSend.Text = EditorSetting("RemoteFiles", project, "")
    txtSend.Enabled = Len(project) > 0
End Sub

' The port of an address such as 127.0.0.1:4711, or "".
Private Function PortOf(ByVal address As String) As String
    Dim at As Long, i As Long
    at = InStrRev(address, ":")
    If at < 2 Or InStr(address, " ") > 0 Or InStr(address, """") > 0 Then Exit Function
    PortOf = Mid$(address, at + 1)
    For i = 1 To Len(PortOf)
        If Mid$(PortOf, i, 1) < "0" Or Mid$(PortOf, i, 1) > "9" Then PortOf = "": Exit Function
    Next i
    If Len(PortOf) > 5 Then PortOf = ""
End Function

Private Sub ShowState()
    Dim port As String
    port = PortOf(Trim$(txtAddress.Text))
    txtAddress.Enabled = chkRemote.Value = 1
    txtToken.Enabled = chkRemote.Value = 1
    cmdBrowse.Enabled = chkRemote.Value = 1
    cmdOK.Enabled = chkRemote.Value = 0 Or Len(port) > 0
    If Len(port) = 0 Then
        lblHint.Caption = "Write the address as HOST:PORT, such as 127.0.0.1:4711."
    Else
        lblHint.Caption = "On that machine, run: wfc debug --listen " & port & vbCrLf & _
            "It is reached through an SSH tunnel to its port, or with a token."
    End If
End Sub

Private Sub chkRemote_Click()
    ShowState
End Sub

Private Sub txtAddress_Change()
    ShowState
End Sub

Private Sub cmdBrowse_Click()
    Dim path As String
    path = frmEditor.PickPath("Choose the token file", "All files|*.*", txtToken.Text, False)
    If Len(path) > 0 Then txtToken.Text = path
End Sub

Private Sub cmdOK_Click()
    KeepEditorSetting "Remote", "On", CStr(chkRemote.Value)
    KeepEditorSetting "Remote", "Address", Trim$(txtAddress.Text)
    KeepEditorSetting "Remote", "Token", Trim$(txtToken.Text)
    If Len(project) > 0 Then KeepEditorSetting "RemoteFiles", project, Trim$(txtSend.Text)
    Accepted = True
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub
