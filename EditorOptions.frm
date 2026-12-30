VERSION 5.00
Begin VB.Form frmOptions
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Options"
   ClientHeight    =   2010
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7200
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2010
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label lblWfc
      Caption         =   "&WFC compiler and debugger (wfc.exe)"
      Height          =   255
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   6840
   End
   Begin VB.TextBox txtWfc
      Height          =   330
      Left            =   180
      TabIndex        =   1
      Top             =   480
      Width           =   5700
   End
   Begin VB.CommandButton cmdBrowse
      Caption         =   "&Browse..."
      Height          =   330
      Left            =   5970
      TabIndex        =   2
      Top             =   480
      Width           =   1050
   End
   Begin VB.Label lblUsed
      Height          =   450
      Left            =   180
      TabIndex        =   6
      Top             =   900
      Width           =   6840
   End
   Begin VB.CommandButton cmdDefault
      Caption         =   "Use &Default"
      Height          =   375
      Left            =   180
      TabIndex        =   3
      Top             =   1455
      Width           =   1350
   End
   Begin VB.CommandButton cmdOK
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4680
      TabIndex        =   4
      Top             =   1455
      Width           =   1125
   End
   Begin VB.CommandButton cmdCancel
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5895
      TabIndex        =   5
      Top             =   1455
      Width           =   1125
   End
End
Attribute VB_Name = "frmOptions"
Attribute VB_PredeclaredId = True
Option Explicit

' Tools > Options: which wfc.exe runs, builds and debugs the project. An empty
' box means the one that belongs to the editor.

Public Accepted As Boolean

Private Sub Form_Load()
    Accepted = False
    txtWfc.Text = EditorSetting("Tools", "Wfc", "")
    ShowUsed
End Sub

' The compiler the box stands for, or "".
Public Function Chosen() As String
    Chosen = ResolveCompiler(txtWfc.Text)
End Function

Private Sub ShowUsed()
    cmdOK.Enabled = Len(Chosen()) > 0 Or Len(Trim$(txtWfc.Text)) = 0
    If Len(Chosen()) = 0 Then
        lblUsed.Caption = IIf(Len(Trim$(txtWfc.Text)) = 0, _
            "No wfc.exe was found beside the editor or on the PATH.", _
            "There is no such file.")
    ElseIf Len(Trim$(txtWfc.Text)) = 0 Then
        lblUsed.Caption = "The default: " & Chosen()
    Else
        lblUsed.Caption = ""
    End If
End Sub

Private Sub txtWfc_Change()
    ShowUsed
End Sub

Private Sub cmdBrowse_Click()
    Dim path As String
    path = frmEditor.PickPath("Choose wfc.exe", "Programs|*.exe", txtWfc.Text, False)
    If Len(path) > 0 Then txtWfc.Text = path
End Sub

Private Sub cmdDefault_Click()
    txtWfc.Text = ""
End Sub

Private Sub cmdOK_Click()
    KeepEditorSetting "Tools", "Wfc", Trim$(txtWfc.Text)
    Accepted = Len(Chosen()) > 0
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub
