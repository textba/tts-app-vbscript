' voice_config.vbs
' VBScript Voice Configuration Manager
' Demonstrates Dictionary objects and configuration handling
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Class: VoiceConfig
' Manages TTS voice settings and presets
' ============================================================
Class VoiceConfig
    Private m_voices      ' Dictionary of voice ID -> voice name
    Private m_defaultVoice
    Private m_rate
    Private m_pitch
    Private m_volume

    Private Sub Class_Initialize()
        Set m_voices = CreateObject("Scripting.Dictionary")
        m_defaultVoice = "Cedric"
        m_rate = 1.0
        m_pitch = 1.0
        m_volume = 1.0

        ' Register default voices
        m_voices.Add "Brian", "Brian"
        m_voices.Add "Ashley", "Ashley"
        m_voices.Add "Alex", "Alex"
        m_voices.Add "Cedric", "Cedric"
        m_voices.Add "Dennis", "Dennis"
        m_voices.Add "Claire", "Claire"
        m_voices.Add "Chloe", "Chloe"
        m_voices.Add "Edward", "Edward"
        m_voices.Add "Jessica", "Jessica"
        m_voices.Add "Oliver", "Oliver"
    End Sub

    Public Property Get VoiceCount()
        VoiceCount = m_voices.Count
    End Property

    Public Property Let DefaultVoice(val)
        If m_voices.Exists(val) Then
            m_defaultVoice = val
        End If
    End Property

    Public Property Get DefaultVoice()
        DefaultVoice = m_defaultVoice
    End Property

    Public Property Let Rate(val)
        If val >= 0.5 And val <= 2.0 Then m_rate = val
    End Property

    Public Property Get Rate()
        Rate = m_rate
    End Property

    Public Property Let Volume(val)
        If val >= 0.0 And val <= 1.0 Then m_volume = val
    End Property

    Public Property Get Volume()
        Volume = m_volume
    End Property

    ' Get array of all voice IDs
    Public Function GetVoiceIds()
        GetVoiceIds = m_voices.Keys
    End Function

    ' Get voice display name by ID
    Public Function GetVoiceName(voiceId)
        If m_voices.Exists(voiceId) Then
            GetVoiceName = m_voices.Item(voiceId)
        Else
            GetVoiceName = ""
        End If
    End Function

    ' Add a custom voice
    Public Sub AddVoice(voiceId, voiceName)
        If Not m_voices.Exists(voiceId) Then
            m_voices.Add voiceId, voiceName
        End If
    End Sub

    ' Serialize config to a string
    Public Function Serialize()
        Dim result
        result = "default=" & m_defaultVoice & vbCrLf
        result = result & "rate=" & m_rate & vbCrLf
        result = result & "volume=" & m_volume & vbCrLf
        result = result & "voice_count=" & m_voices.Count
        Serialize = result
    End Function
End Class


' ============================================================
' Sub: Main
' ============================================================
Sub Main()
    Dim config
    Set config = New VoiceConfig

    WScript.Echo "=== VBScript Voice Config Demo ==="
    WScript.Echo ""
    WScript.Echo "Available voices: " & config.VoiceCount
    WScript.Echo "Default voice: " & config.DefaultVoice
    WScript.Echo ""

    Dim ids, i
    ids = config.GetVoiceIds()
    WScript.Echo "Voice list:"
    For i = 0 To UBound(ids)
        Dim marker
        If ids(i) = config.DefaultVoice Then
            marker = " [DEFAULT]"
        Else
            marker = ""
        End If
        WScript.Echo "  " & ids(i) & " -> " & config.GetVoiceName(ids(i)) & marker
    Next
    WScript.Echo ""

    config.Rate = 1.2
    config.Volume = 0.8
    WScript.Echo "Config:"
    WScript.Echo config.Serialize()

    Set config = Nothing
End Sub

Main
