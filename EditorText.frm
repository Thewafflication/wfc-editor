VERSION 5.00
Begin VB.Form frmText
   Caption         =   "Text"
   ClientHeight    =   6000
   ClientLeft      =   60
   ClientTop       =   390
   ClientWidth     =   10500
   ScaleHeight     =   6000
   ScaleWidth      =   10500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtText
      BeginProperty Font
         Name            =   "Consolas"
         Size            =   10
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6000
      Left            =   0
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   0
      Width           =   10500
   End
   Begin VB.CommandButton cmdClose
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   -3000
      TabIndex        =   1
      Top             =   0
      Width           =   1125
   End
End
Attribute VB_Name = "frmText"
Attribute VB_PredeclaredId = True
Option Explicit

' A window with a text to read: the changes of a file, the history.

Public Sub ShowText(ByVal title As String, ByVal text As String, ByVal owner As Object)
    Caption = title
    txtText.Text = Replace(Replace(text, vbCrLf, vbLf), vbLf, vbCrLf)
    txtText.SelStart = 0
    Show vbModeless, owner
End Sub

Private Sub Form_Resize()
    If ScaleHeight > 300 Then txtText.Move 0, 0, ScaleWidth, ScaleHeight
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
