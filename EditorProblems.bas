Attribute VB_Name = "EditorProblems"
Option Explicit

' What the linter (WFC Lint, ..\wfc-lint\Vb6Lint.bas) says about the files of
' the project, for the Problems panel and the marks under the source.

Public Type SourceProblem
    Path As String
    Line As Long
    Column As Long
    Length As Long
    Severity As Long
    Rule As String
    Message As String
End Type

Public Problems() As SourceProblem
Public ProblemCount As Long

Public Function CanLint(ByVal path As String) As Boolean
    Select Case ExtensionOf(path)
    Case "frm", "bas", "cls", "ctl", "pag", "dob", "dsr": CanLint = True
    End Select
End Function

Public Sub ForgetProblems()
    ProblemCount = 0
    Erase Problems
End Sub

' Takes the problems of one file away.
Public Sub ForgetProblemsOf(ByVal path As String)
    Dim i As Long, kept As Long
    path = LCase$(path)
    For i = 0 To ProblemCount - 1
        If LCase$(Problems(i).Path) <> path Then
            If kept < i Then Problems(kept) = Problems(i)
            kept = kept + 1
        End If
    Next i
    ProblemCount = kept
End Sub

' Looks through the text of a file: its old problems go, the new ones come.
' Returns the line of a .vb6lint file that makes no sense, or "".
Public Function CheckSource(ByVal path As String, ByVal text As String) As String
    Dim i As Long
    ForgetProblemsOf path
    ResetLintRules
    CheckSource = ReadLintSettings(SettingsText(FolderOf(path)))
    LintSource text, ExtensionOf(path)
    If LintCount = 0 Then Exit Function
    If ProblemCount = 0 Then
        ReDim Problems(0 To LintCount - 1)
    Else
        ReDim Preserve Problems(0 To ProblemCount + LintCount - 1)
    End If
    For i = 0 To LintCount - 1
        Problems(ProblemCount).Path = path
        Problems(ProblemCount).Line = LintFindings(i).Line
        Problems(ProblemCount).Column = LintFindings(i).Column
        Problems(ProblemCount).Length = LintFindings(i).Length
        Problems(ProblemCount).Severity = LintFindings(i).Severity
        Problems(ProblemCount).Rule = LintFindings(i).Rule
        Problems(ProblemCount).Message = LintFindings(i).Message
        ProblemCount = ProblemCount + 1
    Next i
End Function

' The nearest .vb6lint, in the folder of the file or one around it.
Private Function SettingsText(ByVal folder As String) As String
    Dim i As Long, text As String
    For i = 1 To 32
        If Len(folder) = 0 Then Exit Function
        If FileExists(folder & ".vb6lint") Then
            If ReadFileText(folder & ".vb6lint", text) Then SettingsText = text
            Exit Function
        End If
        folder = FolderOf(Left$(folder, Len(folder) - 1))
    Next i
End Function

' The color of the mark under the source.
Public Function ProblemColor(ByVal severity As Long) As Long
    Select Case severity
    Case LintError: ProblemColor = &H2020D0
    Case LintWarning: ProblemColor = &H2090D0
    Case Else: ProblemColor = &HB0A080
    End Select
End Function
