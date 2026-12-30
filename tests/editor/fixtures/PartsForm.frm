VERSION 5.00
Begin VB.Form PartsForm
   Caption         =   "Parts"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "PartsForm.frx":0000
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   Begin VB.PictureBox Picture1
      Height          =   495
      Left            =   120
      Picture         =   "PartsForm.frx":048A
      ScaleHeight     =   435
      ScaleWidth      =   435
      TabIndex        =   0
      Top             =   120
      Width           =   495
   End
   Begin VB.ListBox List1
      Height          =   1035
      ItemData        =   "PartsForm.frx":0576
      Left            =   720
      List            =   "PartsForm.frx":054C
      TabIndex        =   1
      Top             =   120
      Width           =   2000
   End
End
Attribute VB_Name = "PartsForm"
Option Explicit

Private Sub Form_Load()
    Dim spare As Long
    Caption = "Parts of " & App.Title
End Sub
