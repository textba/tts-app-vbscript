' history_manager.vbs
' VBScript Question History Manager
' Demonstrates file I/O and simple JSON-like serialization
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Class: HistoryManager
' Manages a list of question/answer pairs persisted to a file
' Uses a simple pipe-delimited format (VBScript lacks native JSON)
' ============================================================
Class HistoryManager
    Private m_filePath
    Private m_maxItems
    Private m_fso

    Private Sub Class_Initialize()
        Set m_fso = CreateObject("Scripting.FileSystemObject")
        m_maxItems = 50
    End Sub

    Public Property Let FilePath(val)
        m_filePath = val
    End Property

    Public Property Let MaxItems(val)
        m_maxItems = val
    End Property

    ' Generate a simple unique ID (timestamp-based)
    Private Function GenerateId()
        Dim dt
        dt = Now
        GenerateId = Year(dt) & Right("0" & Month(dt), 2) & _
                     Right("0" & Day(dt), 2) & "_" & _
                     Right("0" & Hour(dt), 2) & Right("0" & Minute(dt), 2) & _
                     Right("0" & Second(dt), 2) & "_" & Int(Rnd * 9999)
    End Function

    ' Add a new question/answer pair
    Public Sub AddEntry(question, answer)
        Dim entries
        entries = LoadAll()

        ' Prepend new entry
        Dim newEntry
        newEntry = GenerateId() & "|" & EncodeField(question) & "|" & EncodeField(answer)

        Dim newEntries
        If entries = "" Then
            newEntries = newEntry
        Else
            newEntries = newEntry & vbCrLf & entries
        End If

        ' Trim to max items
        Dim lines, trimmed, i
        lines = Split(newEntries, vbCrLf)
        trimmed = ""
        For i = 0 To UBound(lines)
            If i >= m_maxItems Then Exit For
            If i > 0 Then trimmed = trimmed & vbCrLf
            trimmed = trimmed & lines(i)
        Next

        SaveAll trimmed
    End Sub

    ' Delete an entry by ID
    Public Sub DeleteEntry(entryId)
        Dim entries, lines, result, i
        entries = LoadAll()
        If entries = "" Then Exit Sub

        lines = Split(entries, vbCrLf)
        result = ""
        For i = 0 To UBound(lines)
            Dim parts
            parts = Split(lines(i), "|")
            If UBound(parts) >= 0 And parts(0) <> entryId Then
                If result <> "" Then result = result & vbCrLf
                result = result & lines(i)
            End If
        Next

        SaveAll result
    End Sub

    ' Get the count of entries
    Public Function GetCount()
        Dim entries
        entries = LoadAll()
        If entries = "" Then
            GetCount = 0
        Else
            GetCount = UBound(Split(entries, vbCrLf)) + 1
        End If
    End Function

    ' Load all entries as raw string
    Private Function LoadAll()
        If Not m_fso.FileExists(m_filePath) Then
            LoadAll = ""
            Exit Function
        End If

        Dim f
        Set f = m_fso.OpenTextFile(m_filePath, 1)
        If Not f.AtEndOfStream Then
            LoadAll = f.ReadAll
        Else
            LoadAll = ""
        End If
        f.Close
    End Function

    ' Save all entries
    Private Sub SaveAll(content)
        Dim f
        Set f = m_fso.CreateTextFile(m_filePath, True)
        f.Write content
        f.Close
    End Sub

    ' Encode pipe and newline characters in field values
    Private Function EncodeField(val)
        Dim result
        result = Replace(val, "\", "\\")
        result = Replace(result, "|", "\p")
        result = Replace(result, vbCrLf, "\n")
        result = Replace(result, vbCr, "\n")
        result = Replace(result, vbLf, "\n")
        EncodeField = result
    End Function
End Class


' ============================================================
' Sub: Main
' ============================================================
Sub Main()
    WScript.Echo "=== VBScript History Manager Demo ==="
    WScript.Echo ""
    WScript.Echo "This demonstrates VBScript file I/O for managing"
    WScript.Echo "question/answer history with persistence."
    WScript.Echo ""

    Dim mgr
    Set mgr = New HistoryManager
    mgr.FilePath = "demo_history.dat"
    mgr.MaxItems = 50

    ' Simulate adding entries
    mgr.AddEntry "What is TTS?", "Text-to-speech converts written text into spoken audio."
    mgr.AddEntry "How does OCR work?", "OCR uses pattern recognition to extract text from images."

    WScript.Echo "Entries after adding 2: " & mgr.GetCount()
    WScript.Echo "History file written to demo_history.dat"

    Set mgr = Nothing
End Sub

Main
