' chunk_splitter.vbs
' VBScript Text Chunking for TTS API Calls
' Splits long text into API-friendly chunks at sentence boundaries
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Function: SplitIntoChunks
' Splits text into chunks of approximately maxChunkSize characters
' respecting sentence boundaries
' Returns a string with chunks separated by the delimiter
' ============================================================
Function SplitIntoChunks(text, maxChunkSize, delimiter)
    Dim sentences, chunks()
    Dim chunkCount, currentChunk
    Dim i

    ' First split into sentences
    Dim tempSentences()
    Dim sentCount, ch, current
    sentCount = 0
    current = ""

    For i = 1 To Len(text)
        ch = Mid(text, i, 1)
        current = current & ch

        If (ch = "." Or ch = "!" Or ch = "?") Then
            If i = Len(text) Or Mid(text, i + 1, 1) = " " Then
                sentCount = sentCount + 1
                ReDim Preserve tempSentences(sentCount - 1)
                tempSentences(sentCount - 1) = Trim(current)
                current = ""
            End If
        End If
    Next

    If Trim(current) <> "" Then
        sentCount = sentCount + 1
        ReDim Preserve tempSentences(sentCount - 1)
        tempSentences(sentCount - 1) = Trim(current)
    End If

    ' Now group sentences into chunks
    chunkCount = 0
    currentChunk = ""

    For i = 0 To sentCount - 1
        If Len(currentChunk) + Len(tempSentences(i)) + 1 > maxChunkSize _
           And currentChunk <> "" Then
            chunkCount = chunkCount + 1
            ReDim Preserve chunks(chunkCount - 1)
            chunks(chunkCount - 1) = Trim(currentChunk)
            currentChunk = tempSentences(i) & " "
        Else
            currentChunk = currentChunk & tempSentences(i) & " "
        End If
    Next

    If Trim(currentChunk) <> "" Then
        chunkCount = chunkCount + 1
        ReDim Preserve chunks(chunkCount - 1)
        chunks(chunkCount - 1) = Trim(currentChunk)
    End If

    ' Join chunks with delimiter
    Dim result
    result = ""
    For i = 0 To chunkCount - 1
        If i > 0 Then result = result & delimiter
        result = result & chunks(i)
    Next

    SplitIntoChunks = result
End Function


' ============================================================
' Function: GetChunkCount
' Returns how many chunks a text would produce
' ============================================================
Function GetChunkCount(text, maxChunkSize)
    Dim chunked, parts
    chunked = SplitIntoChunks(text, maxChunkSize, "|CHUNK|")
    If chunked = "" Then
        GetChunkCount = 0
    Else
        parts = Split(chunked, "|CHUNK|")
        GetChunkCount = UBound(parts) + 1
    End If
End Function


' ============================================================
' Sub: Main
' ============================================================
Sub Main()
    Dim longText
    longText = "The quick brown fox jumps over the lazy dog. " & _
               "This sentence demonstrates text chunking for TTS APIs. " & _
               "When text is too long for a single API call, we split it. " & _
               "Each chunk respects sentence boundaries. " & _
               "This prevents words from being cut in the middle. " & _
               "The TTS engine processes each chunk independently. " & _
               "Then the audio files are concatenated together. " & _
               "The result is seamless speech output. " & _
               "This approach works well for long documents. " & _
               "It also handles edge cases like abbreviations."

    WScript.Echo "=== VBScript Chunk Splitter Demo ==="
    WScript.Echo ""
    WScript.Echo "Original text length: " & Len(longText) & " characters"
    WScript.Echo "Max chunk size: 150 characters"
    WScript.Echo "Chunk count: " & GetChunkCount(longText, 150)
    WScript.Echo ""

    Dim chunked, parts, i
    chunked = SplitIntoChunks(longText, 150, "|CHUNK|")
    parts = Split(chunked, "|CHUNK|")

    For i = 0 To UBound(parts)
        WScript.Echo "Chunk " & (i + 1) & " (" & Len(parts(i)) & " chars):"
        WScript.Echo "  " & parts(i)
        WScript.Echo ""
    Next
End Sub

Main
