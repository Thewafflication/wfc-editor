VERSION 5.00
Begin VB.Form frmValue
   Caption         =   "Text"
   ClientHeight    =   3600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5400
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   5400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtValue
      Height          =   2640
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   120
      Width           =   5160
   End
   Begin VB.Label lblAbout
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   3180
      Width           =   2500
   End
   Begin VB.CommandButton cmdOK
      Caption         =   "OK"
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   3105
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancel
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4080
      TabIndex        =   3
      Top             =   3105
      Width           =   1200
   End
End
Attribute VB_Name = "frmValue"
Attribute VB_PredeclaredId = True
Option Explicit

' Writes a value of several lines: the text of a text box, the items of a list.

Private accepted As Boolean

Public Function Edit(value As String, ByVal title As String, ByVal about As String, _
                     ByVal owner As Object) As Boolean
    Caption = title
    lblAbout.Caption = about
    txtValue.Text = value
    accepted = False
    Show vbModal, owner
    If accepted Then value = txtValue.Text
    Edit = accepted
    Unload Me
End Function

Private Sub Form_Resize()
    If ScaleWidth < 3000 Or ScaleHeight < 1200 Then Exit Sub
    txtValue.Move 120, 120, ScaleWidth - 240, ScaleHeight - 735
    lblAbout.Top = ScaleHeight - 420
    lblAbout.Width = ScaleWidth - 2900
    cmdOK.Move ScaleWidth - 2640, ScaleHeight - 495
    cmdCancel.Move ScaleWidth - 1320, ScaleHeight - 495
End Sub

Private Sub cmdOK_Click()
    accepted = True
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub
