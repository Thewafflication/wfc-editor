Attribute VB_Name = "Server"
Option Explicit

' Stands for the other machine: a debug server on the loopback address for one
' session. The editor finds its address in the settings. When the session is
' over and the server has ended, served.txt is there. The test gives the folder
' of the case and the wfc.exe in the environment.
Private Declare Function WritePrivateProfileString Lib "kernel32" _
    Alias "WritePrivateProfileStringA" ( _
    ByVal section As String, ByVal key As String, ByVal value As String, _
    ByVal path As String) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)

Sub Main()
    Dim folder As String, text As String, attempt As Long, at As Long, task As Double
    folder = Environ$("WFC_EDITOR_WORK")
    Open folder & "\server.bat" For Output As #1
    Print #1, "@""" & Environ$("WFC_PROGRAM") & """ debug --listen 0 --once > """ & folder & "\server.txt"" 2>&1 < NUL"
    Print #1, "@echo over > """ & folder & "\served.txt"""
    Close #1
    task = Shell("""" & folder & "\server.bat""", vbHide)
    For attempt = 1 To 600
        Sleep 100
        If at = 0 And Len(Dir$(folder & "\server.txt")) > 0 Then
            text = ""
            Open folder & "\server.txt" For Input As #1
            If Not EOF(1) Then Line Input #1, text
            Close #1
            at = InStr(text, "127.0.0.1:")
            If at > 0 Then
                text = Mid$(text, at)
                Call WritePrivateProfileString("Remote", "Address", _
                    Left$(text, InStr(text, " ") - 1), folder & "\..\settings.ini")
            End If
        End If
        If Len(Dir$(folder & "\served.txt")) > 0 Then Exit Sub
    Next attempt
End Sub
