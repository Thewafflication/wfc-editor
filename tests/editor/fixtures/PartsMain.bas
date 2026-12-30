Attribute VB_Name = "PartsMain"
Option Explicit

' Tells how many parts there are.
Public Function PartCount(ByVal first As Long, ByVal last As Long) As Long
    Dim unused As String, i As Long
    For i = first To last
        If i <> 13 Then PartCount = PartCount + 1
    Next i
End Function
