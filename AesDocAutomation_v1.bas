Attribute VB_Name = "LegacyHRAutomationV1"
'==============================================================================
' LEGACY - VERSION 1.0 (ORIGINAL)
'
' This is the original macro I wrote during my internship. It is kept here
' for reference only, to show how the project evolved. The code logic is
' unchanged; only the indentation was restored and this header added.
'
' DO NOT USE THIS VERSION. Use ../src/HRLetterAutomation.bas (v2.0) instead.
'
' Known weaknesses (all fixed in v2.0, see CHANGELOG.md):
'   - ZipCrypto encryption is weak and easy to crack
'   - Shell does not wait for 7-Zip, so the code polls with Dir() loops
'   - An existing archive is added to instead of replaced
'   - Word's hidden ~$ lock files are treated as letters
'   - No error handler: a crash can leave hidden Word running
'   - Name matching is case-sensitive; hardcoded 7-Zip path
'==============================================================================

Sub HR_Automation_Final()

    ' =============================================================
    ' PATHS
    ' =============================================================

    Dim basePath As String
    basePath = ThisWorkbook.Path & "\"

    Dim InputFolder As String
    Dim PDFFolder As String
    Dim OutputFolder As String
    Dim SevenZipPath As String

    InputFolder = basePath & "Year End Letter\"
    PDFFolder = basePath & "PDF (Ignore)\"
    OutputFolder = basePath & "Yr End Ltr (PDfwPw)\"
    SevenZipPath = "C:\Program Files\7-Zip\7z.exe"

    ' =============================================================
    ' CREATE FOLDERS
    ' =============================================================

    On Error Resume Next
    MkDir InputFolder
    MkDir PDFFolder
    MkDir OutputFolder
    On Error GoTo 0

    ' =============================================================
    ' READ PASSWORDS FROM EXCEL
    ' =============================================================

    Dim ws As Worksheet
    Dim dict As Object
    Dim lastRow As Long
    Dim i As Long
    Dim staffName As String
    Dim password As String

    Set ws = ThisWorkbook.Worksheets(1)
    Set dict = CreateObject("Scripting.Dictionary")

    lastRow = ws.UsedRange.Rows.Count

    For i = 2 To lastRow
        staffName = Trim(ws.Cells(i, 1).Value)
        password = Trim(ws.Cells(i, 2).Value)
        If staffName <> "" And password <> "" Then
            dict(staffName) = password
        End If
    Next i

    ' =============================================================
    ' GET ALL WORD FILES
    ' =============================================================

    Dim fileName As String
    Dim fileList() As String
    Dim fileCount As Integer
    Dim idx As Integer

    fileName = Dir(InputFolder & "*.docx")
    fileCount = 0

    Do While fileName <> ""
        fileCount = fileCount + 1
        ReDim Preserve fileList(1 To fileCount)
        fileList(fileCount) = fileName
        fileName = Dir()
    Loop

    If fileCount = 0 Then
        MsgBox "No Word files found in:" & vbCrLf & InputFolder
        Exit Sub
    End If

    ' =============================================================
    ' SETUP WORD
    ' =============================================================

    Dim wdApp As Object
    Dim wdDoc As Object
    Dim pdfPath As String
    Dim zipPath As String
    Dim cmdLine As String
    Dim fileStaffName As String
    Dim dashPos As Integer
    Dim filePassword As String
    Dim successCount As Integer
    Dim failCount As Integer
    Dim waitTime As Long
    Dim errorLog As String
    Dim startTime As Double
    Dim currentTime As Double

    Set wdApp = CreateObject("Word.Application")
    wdApp.Visible = False

    successCount = 0
    failCount = 0
    errorLog = ""

    ' =============================================================
    ' PROCESS EACH FILE
    ' =============================================================

    For idx = 1 To fileCount

        fileName = fileList(idx)

        ' Extract staff name from filename
        dashPos = InStr(fileName, " - ")
        If dashPos > 0 Then
            fileStaffName = Trim(Left(fileName, dashPos - 1))
        Else
            fileStaffName = Replace(fileName, ".docx", "")
        End If

        ' Check if password exists
        If dict.exists(fileStaffName) Then
            filePassword = dict(fileStaffName)

            ' Convert Word to PDF
            pdfPath = PDFFolder & Replace(fileName, ".docx", ".pdf")
            Set wdDoc = wdApp.Documents.Open(InputFolder & fileName)
            wdDoc.ExportAsFixedFormat pdfPath, 17
            wdDoc.Close False

            ' Wait for PDF to be created (using simple loop without TimeValue)
            waitTime = 0
            Do While Dir(pdfPath) = "" And waitTime < 40
                ' Wait approximately 0.5 seconds using Timer
                startTime = Timer
                Do While Timer < startTime + 0.5
                    DoEvents
                Loop
                waitTime = waitTime + 1
            Loop

            ' Check if PDF exists
            If Dir(pdfPath) <> "" Then

                ' Create password-protected ZIP
                zipPath = OutputFolder & Replace(fileName, ".docx", ".zip")
                cmdLine = SevenZipPath & " a -tzip " & Chr(34) & zipPath & Chr(34) & " " & Chr(34) & pdfPath & Chr(34) & " -p" & filePassword & " -mem=ZipCrypto"

                ' Run the command
                Shell cmdLine, 0

                ' Wait for ZIP to be created
                waitTime = 0
                Do While Dir(zipPath) = "" And waitTime < 60
                    startTime = Timer
                    Do While Timer < startTime + 0.5
                        DoEvents
                    Loop
                    waitTime = waitTime + 1
                Loop

                ' Delete temp PDF
                On Error Resume Next
                Kill pdfPath
                On Error GoTo 0

                If Dir(zipPath) <> "" Then
                    successCount = successCount + 1
                Else
                    failCount = failCount + 1
                    errorLog = errorLog & "ZIP failed: " & fileName & vbCrLf
                End If

            Else
                failCount = failCount + 1
                errorLog = errorLog & "PDF failed: " & fileName & vbCrLf
            End If

        Else
            failCount = failCount + 1
            errorLog = errorLog & "No password: " & fileName & " (Staff: " & fileStaffName & ")" & vbCrLf
        End If

    Next idx

    ' =============================================================
    ' CLEAN UP
    ' =============================================================

    wdApp.Quit
    Set wdApp = Nothing

    ' =============================================================
    ' REPORT
    ' =============================================================

    Dim msg As String
    msg = "HR AUTOMATION COMPLETE!" & vbCrLf & _
          "=========================" & vbCrLf & _
          "Total files found: " & fileCount & vbCrLf & _
          "Successful: " & successCount & " file(s)" & vbCrLf & _
          "Failed: " & failCount & " file(s)" & vbCrLf & _
          "=========================" & vbCrLf & _
          "Output folder: " & OutputFolder

    If errorLog <> "" Then
        msg = msg & vbCrLf & vbCrLf & "ERRORS:" & vbCrLf & errorLog
    End If

    MsgBox msg, vbInformation, "HR Automation Complete"

    ' Open Output folder
    Shell "explorer.exe " & Chr(34) & OutputFolder & Chr(34), vbNormalFocus

End Sub
