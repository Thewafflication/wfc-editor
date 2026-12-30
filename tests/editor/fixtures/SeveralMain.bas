Attribute VB_Name = "SeveralMain"
Option Explicit

Public Sub Main()
    Dim c As New Counter
    c.Add 2
    Debug.Print c.Total
End Sub
