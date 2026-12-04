Attribute VB_Name = "HRLetterAutomation"
Option Explicit

'==============================================================================
' HR Letter Automation  (version 2.0)
'
' Converts every Word letter (.docx) in the Input folder to PDF, then wraps
' each PDF in an AES-256 encrypted archive (7z or zip) using a per-person
' password taken from the first worksheet of this workbook.
'
' Flow:   Input\*.docx  ->  temp PDF  ->  Output\*.7z  (password protected)
'
' REQUIRES (all mandatory):
'   - Windows PC (does NOT run on Mac: it needs Windows COM automation)
'   - Microsoft Word and Excel (desktop versions)
'   - 7-Zip installed (free, https://www.7-zip.org). 7-Zip does the encryption;
'     without it this macro cannot create password-protected archives.
'
' Entry point: HR_Letter_Automation
' Passwords are NEVER written to the log file or shown in message boxes.
'==============================================================================

'---------------------------- CONFIGURATION ----------------------------------
Private Const INPUT_FOLDER_NAME As String = "Input"
Private Const OUTPUT_FOLDER_NAME As String = "Output"
Private Const LOG_FILE_NAME As String = "run_log.txt"

' "7z"  = strongest option: AES-256 and the PDF file name is hidden too.
'         Recipient needs 7-Zip (or a compatible tool) to open it.
' "zip" = AES-256 zip. Opens in 7-Zip/WinRAR/etc. but NOT in the built-in
'         Windows Explorer (Explorer only understands old, weak ZipCrypto).
Private Const ARCHIVE_FORMAT As String = "7z"

' Leave empty to auto-detect 7-Zip. Otherwise e.g. "D:\Tools\7-Zip\7z.exe"
Private Const SEVENZIP_PATH_OVERRIDE As String = ""

Private Const CONFIRM_BEFORE_RUN As Boolean = True   ' ask "OK to proceed?"
Private Const VERIFY_ARCHIVE As Boolean = True       ' test each archive after creation
Private Const FIRST_DATA_ROW As Long = 2             ' row 1 = headers
Private Const NAME_SEPARATOR As String = " - "       ' "StaffName - Document.docx"
Private Const MAX_PROBLEMS_SHOWN As Long = 10        ' lines shown in the final popup

' Word / Office / FileSystemObject constants (late binding, so we define them)
Private Const WD_EXPORT_FORMAT_PDF As Long = 17
Private Const WD_ALERTS_NONE As Long = 0
Private Const MSO_AUTOMATION_SECURITY_FORCE_DISABLE As Long = 3
Private Const FSO_TEMPORARY_FOLDER As Long = 2

' Shared FileSystemObject (handles non-English file names correctly,
' unlike VBA's built-in Dir function)
Private fso As Object

'------------------------------ MAIN ROUTINE ---------------------------------
Public Sub HR_Letter_Automation()
    Dim basePath As String, inputDir As String, outputDir As String
    Dim tempDir As String, logPath As String, sevenZip As String
    Dim passwords As Object, warnings As String
    Dim docs As Collection
    Dim wdApp As Object, sh As Object
    Dim i As Long, total As Long
    Dim okCount As Long, failCount As Long
    Dim fileName As String, staff As String, reason As String
    Dim success As Boolean
    Dim problems As String, problemLines As Long
    Dim fatalMsg As String, msg As String
    Dim started As Date

#If Mac Then
    MsgBox "This tool only works on Windows (it needs Windows automation, " & _
           "Microsoft Word and 7-Zip). It cannot run on a Mac.", _
           vbCritical, "HR Letter Automation"
    Exit Sub
#End If

    On Error GoTo Fatal
    started = Now

    '--- Pre-flight checks ----------------------------------------------------
    Set fso = CreateObject("Scripting.FileSystemObject")

    basePath = GetBasePath()
    If Len(basePath) = 0 Then Exit Sub

    inputDir = basePath & INPUT_FOLDER_NAME & "\"
    outputDir = basePath & OUTPUT_FOLDER_NAME & "\"
    tempDir = fso.GetSpecialFolder(FSO_TEMPORARY_FOLDER).Path & "\HRLetterAutomation\"
    logPath = basePath & LOG_FILE_NAME

    If Not FolderExists(inputDir) Then
        EnsureFolder inputDir
        MsgBox "The Input folder did not exist, so it was created:" & vbCrLf & _
               inputDir & vbCrLf & vbCrLf & _
               "Put your Word (.docx) letters in it and run the macro again.", _
               vbInformation, "HR Letter Automation"
        Exit Sub
    End If

    EnsureFolder outputDir
    EnsureFolder tempDir
    If Not FolderExists(outputDir) Or Not FolderExists(tempDir) Then
        MsgBox "Could not create the Output or temporary folder." & vbCrLf & _
               "Check that you have permission to write to:" & vbCrLf & basePath, _
               vbCritical, "HR Letter Automation"
        Exit Sub
    End If

    sevenZip = FindSevenZip()
    If Len(sevenZip) = 0 Then
        MsgBox "7-Zip was not found. It is REQUIRED to create the encrypted files." & _
               vbCrLf & vbCrLf & _
               "Install it from https://www.7-zip.org (64-bit), or set " & _
               "SEVENZIP_PATH_OVERRIDE at the top of the macro.", _
               vbCritical, "HR Letter Automation"
        Exit Sub
    End If

    Set docs = GetDocxFiles(inputDir)
    total = docs.Count
    If total = 0 Then
        MsgBox "No Word (.docx) files found in:" & vbCrLf & inputDir, _
               vbExclamation, "HR Letter Automation"
        Exit Sub
    End If

    Set passwords = LoadPasswords(ThisWorkbook.Worksheets(1), warnings)
    If passwords.Count = 0 Then
        MsgBox "No usable rows found in the password sheet." & vbCrLf & _
               "Column A = staff name, Column B = password, data starts on row " & _
               FIRST_DATA_ROW & ".", vbExclamation, "HR Letter Automation"
        Exit Sub
    End If

    If CONFIRM_BEFORE_RUN Then
        If MsgBox(total & " Word file(s) found in:" & vbCrLf & inputDir & vbCrLf & vbCrLf & _
                  "Create encrypted " & UCase$(ARCHIVE_FORMAT) & " archives in:" & vbCrLf & _
                  outputDir & vbCrLf & vbCrLf & "Proceed?", _
                  vbOKCancel + vbQuestion, "HR Letter Automation") <> vbOK Then Exit Sub
    End If

    '--- Start Word (hidden, macros inside documents disabled) ----------------
    Set sh = CreateObject("WScript.Shell")

    On Error Resume Next
    Set wdApp = CreateObject("Word.Application")
    On Error GoTo Fatal
    If wdApp Is Nothing Then
        MsgBox "Microsoft Word (desktop version) could not be started." & vbCrLf & _
               "It is required to convert the letters to PDF.", _
               vbCritical, "HR Letter Automation"
        Exit Sub
    End If

    wdApp.Visible = False
    wdApp.DisplayAlerts = WD_ALERTS_NONE
    wdApp.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE

    WriteLog logPath, String$(60, "=")
    WriteLog logPath, "Run started. Files: " & total & ", format: " & ARCHIVE_FORMAT
    If Len(warnings) > 0 Then WriteLog logPath, "Password sheet warnings:" & vbCrLf & warnings

    '--- Process each file ------------------------------------------------------
    For i = 1 To total
        fileName = docs(i)
        staff = GetStaffName(fileName)
        reason = ""
        success = False

        Application.StatusBar = "HR Letter Automation: " & i & " of " & total & " - " & fileName
        DoEvents

        If Not passwords.Exists(staff) Then
            reason = "No password in the sheet for staff name '" & staff & "'"
        ElseIf Not IsPasswordSafe(CStr(passwords(staff)), reason) Then
            ' 'reason' has been filled in by IsPasswordSafe
        Else
            success = ProcessFile(wdApp, sh, sevenZip, inputDir, outputDir, tempDir, _
                                  fileName, CStr(passwords(staff)), reason)
        End If

        If success Then
            okCount = okCount + 1
            WriteLog logPath, "OK    " & fileName
        Else
            failCount = failCount + 1
            WriteLog logPath, "FAIL  " & fileName & "  ->  " & reason
            If problemLines < MAX_PROBLEMS_SHOWN Then
                problems = problems & "- " & fileName & ": " & reason & vbCrLf
            End If
            problemLines = problemLines + 1
        End If
    Next i

    WriteLog logPath, "Run finished. OK=" & okCount & " Failed=" & failCount & _
                      " Seconds=" & Format$((Now - started) * 86400#, "0")

Finish:
    On Error Resume Next
    If Not wdApp Is Nothing Then wdApp.Quit False   ' always close hidden Word
    Set wdApp = Nothing
    Application.StatusBar = False
    RemoveFolderIfEmpty tempDir

    msg = "HR LETTER AUTOMATION FINISHED" & vbCrLf & String$(32, "=") & vbCrLf & _
          "Files found:  " & total & vbCrLf & _
          "Successful:   " & okCount & vbCrLf & _
          "Failed:       " & failCount & vbCrLf & String$(32, "=") & vbCrLf & _
          "Output folder: " & outputDir

    If Len(fatalMsg) > 0 Then
        msg = msg & vbCrLf & vbCrLf & "STOPPED EARLY by an unexpected error:" & vbCrLf & fatalMsg
        WriteLog logPath, "STOPPED EARLY: " & fatalMsg
    End If
    If Len(problems) > 0 Then
        msg = msg & vbCrLf & vbCrLf & "PROBLEMS:" & vbCrLf & problems
        If problemLines > MAX_PROBLEMS_SHOWN Then
            msg = msg & "... and " & (problemLines - MAX_PROBLEMS_SHOWN) & _
                  " more (see " & LOG_FILE_NAME & ")" & vbCrLf
        End If
    End If
    If Len(warnings) > 0 Then
        msg = msg & vbCrLf & "Password sheet warnings were written to " & LOG_FILE_NAME & "."
    End If

    MsgBox msg, IIf(failCount = 0 And Len(fatalMsg) = 0, vbInformation, vbExclamation), _
           "HR Letter Automation"

    If okCount > 0 And Not sh Is Nothing Then sh.Run "explorer.exe " & Q(outputDir), 1, False
    Set fso = Nothing
    Exit Sub

Fatal:
    fatalMsg = "Error " & Err.Number & ": " & Err.Description
    Resume Finish
End Sub

'----------------------- PER-FILE PROCESSING ---------------------------------
' Word -> PDF (temp folder) -> encrypted archive -> verify -> delete temp PDF.
' Returns True on success. On failure 'reason' explains why and any partial
' archive is removed, so a half-made file is never left in the Output folder.
Private Function ProcessFile(ByVal wdApp As Object, ByVal sh As Object, _
                             ByVal sevenZip As String, ByVal inputDir As String, _
                             ByVal outputDir As String, ByVal tempDir As String, _
                             ByVal fileName As String, ByVal password As String, _
                             ByRef reason As String) As Boolean
    Dim baseName As String, pdfPath As String, archivePath As String
    Dim cmd As String, exitCode As Long
    Dim doc As Object
    Dim succeeded As Boolean

    succeeded = False
    ProcessFile = False
    baseName = Left$(fileName, Len(fileName) - 5)          ' strip ".docx"
    pdfPath = tempDir & baseName & ".pdf"
    archivePath = outputDir & baseName & "." & ARCHIVE_FORMAT

    On Error GoTo Fail

    ' Remove leftovers. IMPORTANT: "7z a" ADDS to an existing archive, so an old
    ' archive with a different password must be deleted first.
    SafeKill pdfPath
    SafeKill archivePath
    If FileExists(archivePath) Then
        reason = "An old archive with this name exists and cannot be replaced " & _
                 "(is it open in another program?)"
        GoTo Cleanup
    End If

    ' 1) Word -> PDF (ExportAsFixedFormat is synchronous: no waiting loops needed)
    Set doc = wdApp.Documents.Open(FileName:=inputDir & fileName, ReadOnly:=True, _
                                   AddToRecentFiles:=False, Visible:=False)
    doc.ExportAsFixedFormat pdfPath, WD_EXPORT_FORMAT_PDF
    doc.Close False
    Set doc = Nothing

    If Not FileExists(pdfPath) Then
        reason = "PDF was not created (is the Word file corrupted?)"
        GoTo Cleanup
    End If

    ' 2) Encrypted archive. sh.Run with bWaitOnReturn=True blocks until 7-Zip
    '    exits and returns its exit code (0 = success).
    cmd = Q(sevenZip) & " a -t" & ARCHIVE_FORMAT & " " & Q(archivePath) & " " & Q(pdfPath) & _
          " -p" & Q(password) & " -y -bd"
    If ARCHIVE_FORMAT = "7z" Then
        cmd = cmd & " -mhe=on -mx=5"          ' encrypt file names too (7z only)
    Else
        cmd = cmd & " -mem=AES256"            ' AES-256 instead of weak ZipCrypto
    End If

    exitCode = sh.Run(cmd, 0, True)
    If exitCode <> 0 Then
        reason = "7-Zip failed to create the archive (exit code " & exitCode & ")"
        GoTo Cleanup
    End If
    If Not FileExists(archivePath) Then
        reason = "Archive file is missing after 7-Zip finished"
        GoTo Cleanup
    End If

    ' 3) Optional integrity + password test
    If VERIFY_ARCHIVE Then
        cmd = Q(sevenZip) & " t " & Q(archivePath) & " -p" & Q(password) & " -y -bd"
        exitCode = sh.Run(cmd, 0, True)
        If exitCode <> 0 Then
            reason = "Archive failed its integrity test (exit code " & exitCode & ")"
            GoTo Cleanup
        End If
    End If

    succeeded = True

Cleanup:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close False
    SafeKill pdfPath                                  ' never leave an unprotected PDF behind
    If Not succeeded Then SafeKill archivePath        ' never leave a broken archive behind
    ProcessFile = succeeded
    Exit Function

Fail:
    reason = "Error " & Err.Number & ": " & Err.Description
    Resume Cleanup
End Function

'--------------------------- HELPER FUNCTIONS --------------------------------

' Folder that contains this workbook, with trailing backslash ("" if unusable).
Private Function GetBasePath() As String
    Dim p As String
    p = ThisWorkbook.Path
    If Len(p) = 0 Then
        MsgBox "Please save this workbook first, then run the macro again.", _
               vbExclamation, "HR Letter Automation"
        Exit Function
    End If
    If LCase$(Left$(p, 4)) = "http" Then
        MsgBox "This workbook is open from a web/OneDrive/SharePoint address:" & vbCrLf & p & _
               vbCrLf & vbCrLf & "Move it to a normal local folder (e.g. Desktop\HR) and try again.", _
               vbExclamation, "HR Letter Automation"
        Exit Function
    End If
    If Right$(p, 1) <> "\" Then p = p & "\"
    GetBasePath = p
End Function

' Locate 7z.exe (override constant first, then the usual install folders).
Private Function FindSevenZip() As String
    Dim candidates As Variant, c As Variant
    If Len(SEVENZIP_PATH_OVERRIDE) > 0 Then
        If FileExists(SEVENZIP_PATH_OVERRIDE) Then FindSevenZip = SEVENZIP_PATH_OVERRIDE
        Exit Function
    End If
    candidates = Array(Environ$("ProgramFiles") & "\7-Zip\7z.exe", _
                       Environ$("ProgramW6432") & "\7-Zip\7z.exe", _
                       Environ$("ProgramFiles(x86)") & "\7-Zip\7z.exe")
    For Each c In candidates
        If FileExists(CStr(c)) Then
            FindSevenZip = CStr(c)
            Exit Function
        End If
    Next c
End Function

' All .docx files in the folder, skipping Word's hidden "~$" lock files
' (these exist while a document is open and would otherwise be processed).
Private Function GetDocxFiles(ByVal folderPath As String) As Collection
    Dim result As Collection
    Dim f As Object
    Set result = New Collection
    For Each f In fso.GetFolder(folderPath).Files
        If LCase$(Right$(f.Name, 5)) = ".docx" And Left$(f.Name, 2) <> "~$" Then
            result.Add f.Name
        End If
    Next f
    Set GetDocxFiles = result
End Function

' Reads Column A (name) + Column B (password) into a case-insensitive dictionary.
Private Function LoadPasswords(ByVal ws As Worksheet, ByRef warnings As String) As Object
    Dim d As Object
    Dim lastRow As Long, r As Long
    Dim data As Variant
    Dim nm As String, pw As String

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1                                  ' vbTextCompare: "john" = "John"
    Set LoadPasswords = d

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_DATA_ROW Then Exit Function

    data = ws.Range(ws.Cells(FIRST_DATA_ROW, 1), ws.Cells(lastRow, 2)).Value2

    For r = 1 To UBound(data, 1)
        nm = CellText(data(r, 1))
        pw = CellText(data(r, 2))
        If Len(nm) > 0 Then
            If Len(pw) = 0 Then
                warnings = warnings & "  Row " & (r + FIRST_DATA_ROW - 1) & ": '" & nm & "' has no password" & vbCrLf
            Else
                If d.Exists(nm) Then
                    warnings = warnings & "  Row " & (r + FIRST_DATA_ROW - 1) & _
                               ": duplicate name '" & nm & "' (last row wins)" & vbCrLf
                End If
                d(nm) = pw
            End If
        End If
    Next r
End Function

' Cell value -> trimmed text (handles empty cells, errors, non-breaking spaces).
Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    CellText = Trim$(Replace(CStr(v), Chr$(160), " "))
End Function

' "John Tan - PNC Letter.docx"  ->  "John Tan"
Private Function GetStaffName(ByVal fileName As String) As String
    Dim baseName As String, p As Long
    baseName = Left$(fileName, Len(fileName) - 5)
    p = InStr(1, baseName, NAME_SEPARATOR)
    If p > 0 Then
        GetStaffName = Trim$(Left$(baseName, p - 1))
    Else
        GetStaffName = Trim$(baseName)
    End If
End Function

' Characters that would be mangled when the password is passed to 7-Zip on the
' command line. Reject them with a clear message instead of silently creating
' an archive with the wrong password.
Private Function IsPasswordSafe(ByVal pw As String, ByRef reason As String) As Boolean
    IsPasswordSafe = False
    If InStr(pw, Chr$(34)) > 0 Then
        reason = "Password contains a double quote (""), which is not supported"
    ElseIf InStr(pw, "%") > 0 Then
        reason = "Password contains '%', which Windows may expand - please change it"
    ElseIf Right$(pw, 1) = "\" Then
        reason = "Password ends with a backslash, which is not supported"
    Else
        IsPasswordSafe = True
    End If
End Function

Private Function Q(ByVal s As String) As String
    Q = Chr$(34) & s & Chr$(34)
End Function

Private Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = fso.FileExists(path)
End Function

Private Function FolderExists(ByVal path As String) As Boolean
    On Error Resume Next
    FolderExists = fso.FolderExists(path)
End Function

Private Sub EnsureFolder(ByVal path As String)
    On Error Resume Next
    If Not fso.FolderExists(path) Then fso.CreateFolder path
End Sub

' Removes our temp folder, but only if it is completely empty.
Private Sub RemoveFolderIfEmpty(ByVal path As String)
    On Error Resume Next
    If Len(path) = 0 Then Exit Sub
    If fso.FolderExists(path) Then
        If fso.GetFolder(path).Files.Count = 0 And fso.GetFolder(path).SubFolders.Count = 0 Then
            fso.DeleteFolder path, True
        End If
    End If
End Sub

Private Sub SafeKill(ByVal path As String)
    On Error Resume Next
    If fso.FileExists(path) Then fso.DeleteFile path, True   ' True = also read-only files
End Sub

' Appends a timestamped line to the log. Never pass passwords to this.
' Note: VBA file output is ANSI, so non-English characters in names may show as "?".
Private Sub WriteLog(ByVal logPath As String, ByVal text As String)
    Dim n As Integer
    On Error Resume Next
    n = FreeFile
    Open logPath For Append As #n
    Print #n, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & text
    Close #n
End Sub
