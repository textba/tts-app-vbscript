' error_handler.vbs
' VBScript Error Handling Patterns
' Demonstrates On Error Resume Next and structured error management
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Class: ErrorHandler
' Provides structured error handling for VBScript
' (VBScript lacks Try/Catch, so we use On Error Resume Next)
' ============================================================
Class ErrorHandler
    Private m_errors()
    Private m_errorCount
    Private m_logFile

    Private Sub Class_Initialize()
        m_errorCount = 0
        m_logFile = ""
    End Sub

    Public Property Let LogFile(val)
        m_logFile = val
    End Property

    Public Property Get ErrorCount()
        ErrorCount = m_errorCount
    End Property

    ' Record an error
    Public Sub RecordError(source, message, code)
        m_errorCount = m_errorCount + 1
        ReDim Preserve m_errors(m_errorCount - 1)
        m_errors(m_errorCount - 1) = Now & " | " & source & " | " & _
                                      "Code=" & code & " | " & message

        ' Write to log file if configured
        If m_logFile <> "" Then
            On Error Resume Next
            Dim fso, f
            Set fso = CreateObject("Scripting.FileSystemObject")
            Set f = fso.OpenTextFile(m_logFile, 8, True) ' 8 = ForAppending
            f.WriteLine m_errors(m_errorCount - 1)
            f.Close
            On Error GoTo 0
        End If
    End Sub

    ' Check the VBScript Err object and record if there is an error
    ' Returns True if an error was found
    Public Function CheckAndRecord(source)
        If Err.Number <> 0 Then
            RecordError source, Err.Description, Err.Number
            Err.Clear
            CheckAndRecord = True
        Else
            CheckAndRecord = False
        End If
    End Function

    ' Get all errors as a formatted string
    Public Function GetReport()
        If m_errorCount = 0 Then
            GetReport = "No errors recorded."
            Exit Function
        End If

        Dim report, i
        report = "Error Report (" & m_errorCount & " errors):" & vbCrLf
        report = report & String(40, "-") & vbCrLf

        For i = 0 To m_errorCount - 1
            report = report & (i + 1) & ". " & m_errors(i) & vbCrLf
        Next

        GetReport = report
    End Function

    ' Clear all recorded errors
    Public Sub ClearErrors()
        m_errorCount = 0
        Erase m_errors
    End Sub

    ' Check if there are any errors
    Public Function HasErrors()
        HasErrors = (m_errorCount > 0)
    End Function
End Class


' ============================================================
' Function: SafeDivide
' Demonstrates safe division with error handling
' ============================================================
Function SafeDivide(a, b, ByRef errHandler)
    On Error Resume Next
    SafeDivide = a / b
    If errHandler.CheckAndRecord("SafeDivide") Then
        SafeDivide = 0
    End If
    On Error GoTo 0
End Function


' ============================================================
' Function: SafeFileRead
' Demonstrates safe file reading with error handling
' ============================================================
Function SafeFileRead(path, ByRef errHandler)
    On Error Resume Next
    Dim fso, f, content
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(path) Then
        errHandler.RecordError "SafeFileRead", "File not found: " & path, -1
        SafeFileRead = ""
        Exit Function
    End If

    Set f = fso.OpenTextFile(path, 1)
    content = f.ReadAll
    f.Close

    If errHandler.CheckAndRecord("SafeFileRead") Then
        SafeFileRead = ""
    Else
        SafeFileRead = content
    End If
    On Error GoTo 0
End Function


' ============================================================
' Sub: Main
' ============================================================
Sub Main()
    WScript.Echo "=== VBScript Error Handler Demo ==="
    WScript.Echo ""

    Dim handler
    Set handler = New ErrorHandler

    ' Test safe division
    Dim result
    result = SafeDivide(10, 3, handler)
    WScript.Echo "10 / 3 = " & Round(result, 4)

    result = SafeDivide(10, 0, handler)
    WScript.Echo "10 / 0 = " & result & " (caught division by zero)"

    ' Test safe file read
    Dim content
    content = SafeFileRead("nonexistent_file.txt", handler)
    WScript.Echo "Read missing file: '" & content & "'"

    WScript.Echo ""
    WScript.Echo handler.GetReport()

    Set handler = Nothing
End Sub

Main
