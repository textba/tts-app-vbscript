' video_config.vbs
' VBScript Video Configuration and Resolution Manager
' Demonstrates Select Case, data structures, and computation
' NOTE: VBScript only runs on Windows via WSH (Windows Script Host)

Option Explicit

' ============================================================
' Class: VideoConfig
' Manages video resolution and orientation settings
' ============================================================
Class VideoConfig
    Private m_orientation   ' "portrait" or "landscape"
    Private m_resolution    ' "720p" or "1080p"
    Private m_frameRate

    Private Sub Class_Initialize()
        m_orientation = "portrait"
        m_resolution = "1080p"
        m_frameRate = 30
    End Sub

    Public Property Let Orientation(val)
        Select Case LCase(val)
            Case "portrait", "landscape"
                m_orientation = LCase(val)
            Case Else
                m_orientation = "portrait"
        End Select
    End Property

    Public Property Get Orientation()
        Orientation = m_orientation
    End Property

    Public Property Let Resolution(val)
        Select Case LCase(val)
            Case "720p", "1080p"
                m_resolution = LCase(val)
            Case Else
                m_resolution = "1080p"
        End Select
    End Property

    Public Property Get Resolution()
        Resolution = m_resolution
    End Property

    Public Property Let FrameRate(val)
        If val >= 15 And val <= 60 Then m_frameRate = val
    End Property

    Public Property Get FrameRate()
        FrameRate = m_frameRate
    End Property

    ' Get output width based on orientation and resolution
    Public Function GetWidth()
        Select Case m_orientation & "_" & m_resolution
            Case "landscape_720p":  GetWidth = 1280
            Case "landscape_1080p": GetWidth = 1920
            Case "portrait_720p":   GetWidth = 720
            Case "portrait_1080p":  GetWidth = 1080
            Case Else:              GetWidth = 1080
        End Select
    End Function

    ' Get output height
    Public Function GetHeight()
        Select Case m_orientation & "_" & m_resolution
            Case "landscape_720p":  GetHeight = 720
            Case "landscape_1080p": GetHeight = 1080
            Case "portrait_720p":   GetHeight = 1280
            Case "portrait_1080p":  GetHeight = 1920
            Case Else:              GetHeight = 1920
        End Select
    End Function

    ' Calculate scroll speed for image panning
    Public Function CalcScrollSpeed(imageHeight, audioDuration)
        Dim scrollDist
        scrollDist = imageHeight - GetHeight()
        If scrollDist <= 0 Or audioDuration <= 0 Then
            CalcScrollSpeed = 0
        Else
            CalcScrollSpeed = Round(scrollDist / audioDuration, 2)
        End If
    End Function

    ' Estimate output file size in MB (rough)
    Public Function EstimateFileSize(durationSeconds)
        Dim bitrate  ' approximate bitrate in kbps
        If m_resolution = "1080p" Then
            bitrate = 4000
        Else
            bitrate = 2000
        End If
        EstimateFileSize = Round((bitrate * durationSeconds) / 8 / 1024, 1)
    End Function

    ' Format as display string
    Public Function ToString()
        ToString = GetWidth() & "x" & GetHeight() & " @ " & _
                   m_frameRate & "fps (" & m_orientation & " " & m_resolution & ")"
    End Function
End Class


' ============================================================
' Sub: Main
' ============================================================
Sub Main()
    WScript.Echo "=== VBScript Video Config Demo ==="
    WScript.Echo ""

    Dim vc
    Set vc = New VideoConfig

    ' Portrait 1080p
    vc.Orientation = "portrait"
    vc.Resolution = "1080p"
    WScript.Echo "Portrait 1080p: " & vc.ToString()
    WScript.Echo "  Estimated 60s file size: " & vc.EstimateFileSize(60) & " MB"
    WScript.Echo "  Scroll speed (5000px image, 30s): " & vc.CalcScrollSpeed(5000, 30) & " px/s"
    WScript.Echo ""

    ' Landscape 720p
    vc.Orientation = "landscape"
    vc.Resolution = "720p"
    WScript.Echo "Landscape 720p: " & vc.ToString()
    WScript.Echo "  Estimated 60s file size: " & vc.EstimateFileSize(60) & " MB"
    WScript.Echo ""

    ' Landscape 1080p
    vc.Orientation = "landscape"
    vc.Resolution = "1080p"
    WScript.Echo "Landscape 1080p: " & vc.ToString()

    Set vc = Nothing
End Sub

Main
