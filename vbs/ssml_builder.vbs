' ssml_builder.vbs
' VBScript SSML (Speech Synthesis Markup Language) Builder
' Demonstrates building SSML tags for TTS engines
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Class: SSMLBuilder
' Builds SSML markup for speech synthesis
' ============================================================
Class SSMLBuilder
    Private m_content
    Private m_lang

    Private Sub Class_Initialize()
        m_content = ""
        m_lang = "en-US"
    End Sub

    Public Property Let Language(val)
        m_lang = val
    End Property

    ' Add plain text
    Public Sub AddText(text)
        m_content = m_content & EscapeXml(text)
    End Sub

    ' Add a pause/break in milliseconds
    Public Sub AddBreak(milliseconds)
        m_content = m_content & "<break time=""" & milliseconds & "ms""/>"
    End Sub

    ' Add emphasis (strong, moderate, reduced)
    Public Sub AddEmphasis(text, level)
        m_content = m_content & "<emphasis level=""" & level & """>" & _
                    EscapeXml(text) & "</emphasis>"
    End Sub

    ' Add a prosody wrapper (rate, pitch, volume)
    Public Sub AddProsody(text, rate, pitch, volume)
        Dim attrs
        attrs = ""
        If rate <> "" Then attrs = attrs & " rate=""" & rate & """"
        If pitch <> "" Then attrs = attrs & " pitch=""" & pitch & """"
        If volume <> "" Then attrs = attrs & " volume=""" & volume & """"
        m_content = m_content & "<prosody" & attrs & ">" & _
                    EscapeXml(text) & "</prosody>"
    End Sub

    ' Say text as a specific interpret-as type (characters, cardinal, date, etc.)
    Public Sub AddSayAs(text, interpretAs)
        m_content = m_content & "<say-as interpret-as=""" & interpretAs & """>" & _
                    EscapeXml(text) & "</say-as>"
    End Sub

    ' Add a phoneme for precise pronunciation
    Public Sub AddPhoneme(text, alphabet, ph)
        m_content = m_content & "<phoneme alphabet=""" & alphabet & """ ph=""" & _
                    ph & """>" & EscapeXml(text) & "</phoneme>"
    End Sub

    ' Build the complete SSML document
    Public Function Build()
        Build = "<speak version=""1.0"" xmlns=""http://www.w3.org/2001/10/synthesis"" " & _
                "xml:lang=""" & m_lang & """>" & vbCrLf & _
                "  " & m_content & vbCrLf & _
                "</speak>"
    End Function

    ' Reset builder
    Public Sub Clear()
        m_content = ""
    End Sub

    ' Helper: escape XML special characters
    Private Function EscapeXml(text)
        Dim result
        result = text
        result = Replace(result, "&", "&amp;")
        result = Replace(result, "<", "&lt;")
        result = Replace(result, ">", "&gt;")
        result = Replace(result, """", "&quot;")
        result = Replace(result, "'", "&apos;")
        EscapeXml = result
    End Function
End Class


' ============================================================
' Sub: Main - Demonstrate SSML building
' ============================================================
Sub Main()
    Dim builder
    Set builder = New SSMLBuilder
    builder.Language = "en-US"

    builder.AddText "Welcome to the text to speech application. "
    builder.AddBreak 500
    builder.AddEmphasis "This is important!", "strong"
    builder.AddText " "
    builder.AddProsody "Speaking slowly now.", "slow", "", ""
    builder.AddText " "
    builder.AddSayAs "12345", "characters"
    builder.AddText " "
    builder.AddProsody "And now whispering.", "", "low", "soft"

    WScript.Echo "=== VBScript SSML Builder Demo ==="
    WScript.Echo ""
    WScript.Echo builder.Build()

    Set builder = Nothing
End Sub

Main
