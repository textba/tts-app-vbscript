' api_request_builder.vbs
' VBScript HTTP API Request Builder
' Demonstrates building HTTP request payloads for TTS and AI APIs
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Class: APIRequestBuilder
' Builds JSON payloads for REST API calls
' VBScript lacks native JSON, so we build strings manually
' ============================================================
Class APIRequestBuilder
    Private m_fields    ' Dictionary of key-value pairs
    Private m_baseUrl
    Private m_headers   ' Dictionary of header key-value pairs

    Private Sub Class_Initialize()
        Set m_fields = CreateObject("Scripting.Dictionary")
        Set m_headers = CreateObject("Scripting.Dictionary")
        m_baseUrl = ""
    End Sub

    Public Property Let BaseUrl(val)
        m_baseUrl = val
    End Property

    Public Property Get BaseUrl()
        BaseUrl = m_baseUrl
    End Property

    ' Add a string field to the JSON body
    Public Sub AddStringField(key, value)
        m_fields.Item(key) = """" & EscapeJsonString(CStr(value)) & """"
    End Sub

    ' Add a numeric field to the JSON body
    Public Sub AddNumberField(key, value)
        m_fields.Item(key) = CStr(value)
    End Sub

    ' Add a boolean field
    Public Sub AddBoolField(key, value)
        If value Then
            m_fields.Item(key) = "true"
        Else
            m_fields.Item(key) = "false"
        End If
    End Sub

    ' Add a request header
    Public Sub AddHeader(key, value)
        m_headers.Item(key) = value
    End Sub

    ' Build JSON body string
    Public Function BuildJson()
        Dim keys, result, i
        keys = m_fields.Keys

        result = "{"
        For i = 0 To m_fields.Count - 1
            If i > 0 Then result = result & ", "
            result = result & """" & keys(i) & """: " & m_fields.Item(keys(i))
        Next
        result = result & "}"

        BuildJson = result
    End Function

    ' Build complete request description
    Public Function Describe()
        Dim desc
        desc = "POST " & m_baseUrl & vbCrLf

        Dim hKeys, i
        hKeys = m_headers.Keys
        For i = 0 To m_headers.Count - 1
            desc = desc & hKeys(i) & ": " & m_headers.Item(hKeys(i)) & vbCrLf
        Next

        desc = desc & vbCrLf & BuildJson()
        Describe = desc
    End Function

    ' Clear all fields
    Public Sub Clear()
        m_fields.RemoveAll
    End Sub

    ' Escape special characters in JSON strings
    Private Function EscapeJsonString(s)
        Dim result
        result = s
        result = Replace(result, "\", "\\")
        result = Replace(result, """", "\""")
        result = Replace(result, vbCr, "\r")
        result = Replace(result, vbLf, "\n")
        result = Replace(result, vbTab, "\t")
        EscapeJsonString = result
    End Function
End Class


' ============================================================
' Function: BuildTTSRequest
' Builds an Inworld TTS API request
' ============================================================
Function BuildTTSRequest(text, voiceId, apiKey)
    Dim builder
    Set builder = New APIRequestBuilder
    builder.BaseUrl = "https://api.inworld.ai/tts/v1/voice"
    builder.AddHeader "Authorization", "Basic " & apiKey
    builder.AddHeader "Content-Type", "application/json"
    builder.AddStringField "text", text
    builder.AddStringField "voiceId", voiceId
    builder.AddStringField "modelId", "inworld-tts-1.5-max"

    BuildTTSRequest = builder.Describe()
    Set builder = Nothing
End Function


' ============================================================
' Function: BuildAIRequest
' Builds an OpenAI Chat Completion request
' ============================================================
Function BuildAIRequest(question, targetChars, apiKey)
    Dim builder
    Set builder = New APIRequestBuilder
    builder.BaseUrl = "https://api.openai.com/v1/chat/completions"
    builder.AddHeader "Authorization", "Bearer " & apiKey
    builder.AddHeader "Content-Type", "application/json"
    builder.AddStringField "model", "gpt-4o"
    builder.AddNumberField "max_tokens", 4096

    BuildAIRequest = builder.Describe()
    Set builder = Nothing
End Function


' ============================================================
' Sub: Main
' ============================================================
Sub Main()
    WScript.Echo "=== VBScript API Request Builder Demo ==="
    WScript.Echo ""

    WScript.Echo "--- TTS Request ---"
    WScript.Echo BuildTTSRequest("Hello world!", "Cedric", "BASE64KEY...")
    WScript.Echo ""

    WScript.Echo "--- AI Request ---"
    WScript.Echo BuildAIRequest("What is TTS?", 1700, "sk-...")
End Sub

Main
