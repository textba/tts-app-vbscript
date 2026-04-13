' speech_rate_calc.vbs
' VBScript Speech Rate and Duration Calculator
' Demonstrates math functions and time formatting
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Constants for speech rate calculations
' ============================================================
Const AVG_CHARS_PER_SECOND = 15
Const AVG_WORDS_PER_MINUTE = 150
Const MAX_CHUNK_CHARS = 1000

' ============================================================
' Function: CharsToSeconds
' Convert character count to estimated speech duration
' ============================================================
Function CharsToSeconds(charCount)
    If charCount <= 0 Then
        CharsToSeconds = 0
    Else
        CharsToSeconds = Round(charCount / AVG_CHARS_PER_SECOND, 1)
    End If
End Function

' ============================================================
' Function: SecondsToChars
' Convert desired speech duration to target character count
' ============================================================
Function SecondsToChars(seconds)
    If seconds <= 0 Then
        SecondsToChars = 0
    Else
        SecondsToChars = Int(seconds * AVG_CHARS_PER_SECOND)
    End If
End Function

' ============================================================
' Function: WordsToSeconds
' Estimate duration from word count
' ============================================================
Function WordsToSeconds(wordCount)
    If wordCount <= 0 Then
        WordsToSeconds = 0
    Else
        WordsToSeconds = Round(wordCount / AVG_WORDS_PER_MINUTE * 60, 1)
    End If
End Function

' ============================================================
' Function: FormatDuration
' Format seconds into MM:SS display string
' ============================================================
Function FormatDuration(totalSeconds)
    Dim mins, secs
    mins = Int(totalSeconds / 60)
    secs = Int(totalSeconds Mod 60)
    FormatDuration = Right("0" & mins, 2) & ":" & Right("0" & secs, 2)
End Function

' ============================================================
' Function: CalcChunksNeeded
' Calculate how many TTS API chunks are needed
' ============================================================
Function CalcChunksNeeded(text)
    Dim textLen
    textLen = Len(text)
    If textLen <= 0 Then
        CalcChunksNeeded = 0
    ElseIf textLen <= MAX_CHUNK_CHARS Then
        CalcChunksNeeded = 1
    Else
        CalcChunksNeeded = Int(textLen / MAX_CHUNK_CHARS) + 1
    End If
End Function

' ============================================================
' Function: CalcProportionalDurations
' Given sentences and total duration, calculate per-sentence duration
' Returns a pipe-delimited string of durations
' ============================================================
Function CalcProportionalDurations(sentenceLengths, totalDuration)
    Dim totalChars, i, result
    totalChars = 0

    ' sentenceLengths is a pipe-delimited string of integers
    Dim parts
    parts = Split(sentenceLengths, "|")

    For i = 0 To UBound(parts)
        totalChars = totalChars + CInt(parts(i))
    Next

    If totalChars = 0 Then
        CalcProportionalDurations = ""
        Exit Function
    End If

    result = ""
    For i = 0 To UBound(parts)
        Dim dur
        dur = Round((CInt(parts(i)) / totalChars) * totalDuration, 2)
        ' Minimum 2 seconds per sentence
        If dur < 2.0 Then dur = 2.0
        If i > 0 Then result = result & "|"
        result = result & CStr(dur)
    Next

    CalcProportionalDurations = result
End Function


' ============================================================
' Sub: Main
' ============================================================
Sub Main()
    WScript.Echo "=== VBScript Speech Rate Calculator Demo ==="
    WScript.Echo ""

    Dim sampleText
    sampleText = "This is a sample text for TTS processing. " & _
                 "It contains multiple sentences to demonstrate duration calculation. " & _
                 "The calculator estimates how long each part takes to speak."

    WScript.Echo "Text length: " & Len(sampleText) & " characters"
    WScript.Echo "Word count: " & (UBound(Split(sampleText, " ")) + 1)
    WScript.Echo ""

    WScript.Echo "Estimated duration (by chars): " & CharsToSeconds(Len(sampleText)) & "s (" & FormatDuration(CharsToSeconds(Len(sampleText))) & ")"
    WScript.Echo "Estimated duration (by words): " & WordsToSeconds(UBound(Split(sampleText, " ")) + 1) & "s"
    WScript.Echo ""

    WScript.Echo "Target 60s video needs: " & SecondsToChars(60) & " characters"
    WScript.Echo "Target 120s video needs: " & SecondsToChars(120) & " characters"
    WScript.Echo ""

    WScript.Echo "Chunks needed: " & CalcChunksNeeded(sampleText)
    WScript.Echo ""

    ' Proportional durations for 3 sentences of varying lengths
    WScript.Echo "Proportional durations for sentences (45|85|50 chars) in 12s:"
    WScript.Echo "  " & CalcProportionalDurations("45|85|50", 12)
End Sub

Main
