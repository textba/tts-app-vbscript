' text_processing.vbs
' VBScript Text Processing Utilities for TTS Application
' Demonstrates VBScript string manipulation functions
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Function: CleanTextForSpeech
' Strips non-printable characters and normalizes whitespace
' ============================================================
Function CleanTextForSpeech(rawText)
    Dim result
    Dim i, ch, code
    result = ""

    For i = 1 To Len(rawText)
        ch = Mid(rawText, i, 1)
        code = Asc(ch)

        ' Keep printable ASCII and common whitespace
        If code = 10 Or code = 13 Or code = 9 Then
            result = result & " "
        ElseIf code >= 32 And code <= 126 Then
            result = result & ch
        End If
    Next

    ' Collapse multiple spaces into one
    Dim prevResult
    Do
        prevResult = result
        result = Replace(result, "  ", " ")
    Loop While result <> prevResult

    CleanTextForSpeech = Trim(result)
End Function


' ============================================================
' Function: SplitIntoSentences
' Splits text at sentence boundaries (. ! ?)
' Returns an array of sentence strings
' ============================================================
Function SplitIntoSentences(text)
    Dim sentences()
    Dim count, i, ch, current
    count = 0
    current = ""

    For i = 1 To Len(text)
        ch = Mid(text, i, 1)
        current = current & ch

        If ch = "." Or ch = "!" Or ch = "?" Then
            ' Check if next char is a space or end of string
            If i = Len(text) Or Mid(text, i + 1, 1) = " " Then
                count = count + 1
                ReDim Preserve sentences(count - 1)
                sentences(count - 1) = Trim(current)
                current = ""
            End If
        End If
    Next

    ' Leftover text without terminal punctuation
    If Trim(current) <> "" Then
        count = count + 1
        ReDim Preserve sentences(count - 1)
        sentences(count - 1) = Trim(current)
    End If

    SplitIntoSentences = sentences
End Function


' ============================================================
' Function: WordWrap
' Wraps text to a specified line width
' ============================================================
Function WordWrap(text, maxWidth)
    Dim words, result, currentLine
    Dim i

    words = Split(text, " ")
    result = ""
    currentLine = ""

    For i = 0 To UBound(words)
        If Len(currentLine) + Len(words(i)) + 1 > maxWidth And currentLine <> "" Then
            result = result & currentLine & vbCrLf
            currentLine = words(i)
        Else
            If currentLine = "" Then
                currentLine = words(i)
            Else
                currentLine = currentLine & " " & words(i)
            End If
        End If
    Next

    If currentLine <> "" Then
        result = result & currentLine
    End If

    WordWrap = result
End Function


' ============================================================
' Function: EstimateSpeechDuration
' Estimates how long text will take to speak (in seconds)
' Based on average speaking rate of ~150 words per minute
' ============================================================
Function EstimateSpeechDuration(text, wordsPerMinute)
    Dim wordCount
    Dim words

    If wordsPerMinute <= 0 Then wordsPerMinute = 150

    words = Split(Trim(text), " ")
    wordCount = UBound(words) + 1

    EstimateSpeechDuration = Round(wordCount / wordsPerMinute * 60, 1)
End Function


' ============================================================
' Function: CountCharacters
' Returns character count excluding whitespace
' ============================================================
Function CountCharacters(text)
    Dim i, count
    count = 0

    For i = 1 To Len(text)
        If Mid(text, i, 1) <> " " And Mid(text, i, 1) <> vbCr And _
           Mid(text, i, 1) <> vbLf And Mid(text, i, 1) <> vbTab Then
            count = count + 1
        End If
    Next

    CountCharacters = count
End Function


' ============================================================
' Sub: Main - Demonstrate all functions
' ============================================================
Sub Main()
    Dim sampleText
    sampleText = "Hello world! This is a TTS application demo. " & _
                 "It processes text for speech synthesis. " & _
                 "VBScript handles the text manipulation logic."

    WScript.Echo "=== VBScript Text Processing Demo ==="
    WScript.Echo ""

    WScript.Echo "Original: " & sampleText
    WScript.Echo ""

    WScript.Echo "Cleaned: " & CleanTextForSpeech(sampleText)
    WScript.Echo ""

    Dim sentences
    sentences = SplitIntoSentences(sampleText)
    WScript.Echo "Sentences found: " & (UBound(sentences) + 1)
    Dim s
    For Each s In sentences
        WScript.Echo "  -> " & s
    Next
    WScript.Echo ""

    WScript.Echo "Word-wrapped to 40 chars:"
    WScript.Echo WordWrap(sampleText, 40)
    WScript.Echo ""

    WScript.Echo "Estimated duration: " & EstimateSpeechDuration(sampleText, 150) & " seconds"
    WScript.Echo "Character count: " & CountCharacters(sampleText)
End Sub

Main
