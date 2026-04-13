' image_text_extractor.vbs
' VBScript Image/OCR Text Post-Processing
' Demonstrates text cleanup after OCR extraction
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Function: CleanOCRText
' Cleans up common OCR artifacts and normalizes text
' ============================================================
Function CleanOCRText(rawOCR)
    Dim result
    result = rawOCR

    ' Replace common OCR misreads
    result = Replace(result, "|", "l")    ' pipe -> lowercase L
    result = Replace(result, "0", "O")    ' Only in certain contexts

    ' Remove stray single characters that are likely noise
    Dim lines, cleaned, i
    lines = Split(result, vbLf)
    cleaned = ""

    For i = 0 To UBound(lines)
        Dim trimLine
        trimLine = Trim(lines(i))

        ' Skip lines that are just 1 non-letter character
        If Len(trimLine) > 1 Or _
           (Len(trimLine) = 1 And trimLine >= "A" And trimLine <= "z") Then
            If cleaned <> "" Then cleaned = cleaned & " "
            cleaned = cleaned & trimLine
        End If
    Next

    ' Collapse whitespace
    Dim prev
    Do
        prev = cleaned
        cleaned = Replace(cleaned, "  ", " ")
    Loop While cleaned <> prev

    CleanOCRText = Trim(cleaned)
End Function


' ============================================================
' Function: ExtractParagraphs
' Groups text into paragraphs based on blank line detection
' ============================================================
Function ExtractParagraphs(text)
    Dim lines, paragraphs()
    Dim pCount, current, i

    lines = Split(text, vbLf)
    pCount = 0
    current = ""

    For i = 0 To UBound(lines)
        If Trim(lines(i)) = "" Then
            If Trim(current) <> "" Then
                pCount = pCount + 1
                ReDim Preserve paragraphs(pCount - 1)
                paragraphs(pCount - 1) = Trim(current)
                current = ""
            End If
        Else
            current = current & " " & Trim(lines(i))
        End If
    Next

    If Trim(current) <> "" Then
        pCount = pCount + 1
        ReDim Preserve paragraphs(pCount - 1)
        paragraphs(pCount - 1) = Trim(current)
    End If

    ExtractParagraphs = paragraphs
End Function


' ============================================================
' Function: FormatForSpeech
' Prepares OCR text for natural speech synthesis
' ============================================================
Function FormatForSpeech(text)
    Dim result
    result = text

    ' Expand common abbreviations
    result = Replace(result, "Dr.", "Doctor")
    result = Replace(result, "Mr.", "Mister")
    result = Replace(result, "Mrs.", "Missus")
    result = Replace(result, "St.", "Street")
    result = Replace(result, "Ave.", "Avenue")
    result = Replace(result, "etc.", "etcetera")
    result = Replace(result, "vs.", "versus")
    result = Replace(result, "e.g.", "for example")
    result = Replace(result, "i.e.", "that is")

    ' Add pauses after paragraph breaks
    result = Replace(result, vbCrLf & vbCrLf, ". ... ")

    FormatForSpeech = result
End Function


' ============================================================
' Sub: Main
' ============================================================
Sub Main()
    Dim sampleOCR
    sampleOCR = "He||o World!" & vbLf & _
                "Th1s is a samp|e OCR text." & vbLf & _
                "Dr. Smith went to St. Main etc." & vbLf & _
                "" & vbLf & _
                "Second paragraph here." & vbLf & _
                "It has mu|tip|e sentences."

    WScript.Echo "=== VBScript OCR Text Extractor Demo ==="
    WScript.Echo ""
    WScript.Echo "Raw OCR output:"
    WScript.Echo sampleOCR
    WScript.Echo ""

    WScript.Echo "Cleaned:"
    WScript.Echo CleanOCRText(sampleOCR)
    WScript.Echo ""

    WScript.Echo "Formatted for speech:"
    WScript.Echo FormatForSpeech(CleanOCRText(sampleOCR))
End Sub

Main
