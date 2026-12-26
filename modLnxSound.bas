Attribute VB_Name = "modLnxSound"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxSound
' Purpose: low-latency waveOut playback of the core's 44.1 kHz stereo ring.
' Blocks are 5.8 ms each. The service starts after a full target cushion is
' buffered, keeps up to eight blocks queued (~46 ms), absorbs 60 Hz host jitter
' in the ring, and only trims a genuinely excessive backlog with a short fade.
' ============================================================================

Private Const CUSHION_BUFS  As Long = 8
Private Const TARGET_BUFS   As Long = 8
Private Const MAX_RING_BUFS As Long = 16

Public gLnxAudioOK                        As Boolean
Public gLnxAudioUnderruns                 As Long
Public gLnxAudioBlocks                    As Long
Public gLnxAudioLastError                 As Long
Private mHwo                              As Long
Private mHdr(0 To LNX_AUDIO_BUFS - 1)     As WAVEHDR
Private mHdrBusy(0 To LNX_AUDIO_BUFS - 1) As Boolean
Private mStarted                          As Boolean
Private mNeedFade                         As Boolean

'================================================
' LnxSound_Init
'================================================
Public Function LnxSound_Init() As Boolean
    Dim wfx As WAVEFORMATEX
    Dim rc  As Long
    Dim i   As Long
    LnxSound_Shutdown
    gLnxAudioOK = False
    gLnxAudioUnderruns = 0
    gLnxAudioBlocks = 0
    gLnxAudioLastError = 0
    mStarted = False
    mNeedFade = True
    For i = 0 To LNX_AUDIO_BUFS - 1
        mHdrBusy(i) = False
    Next i
    If Not gUseAudio Then Exit Function
    wfx.wFormatTag = 1
    wfx.nChannels = 2
    wfx.nSamplesPerSec = LNX_AUDIO_RATE
    wfx.wBitsPerSample = 16
    wfx.nBlockAlign = 4
    wfx.nAvgBytesPerSec = LNX_AUDIO_RATE * 4
    wfx.cbSize = 0
    rc = waveOutOpen(mHwo, WAVE_MAPPER, wfx, 0, 0, 0)
    If rc <> 0 Then
        mHwo = 0
        gLnxAudioLastError = rc
        gLnxAudioOK = False
        gAudioEnabled = False
        Exit Function
    End If
    gLnxAudioOK = True
    Audio_Clear
    LnxSound_SyncState
    LnxSound_Init = True
End Function

'================================================
' LnxSound_Shutdown
'================================================
Public Sub LnxSound_Shutdown()
    Dim i       As Long
    Dim attempt As Long
    Dim pending As Boolean
    If mHwo <> 0 Then
        waveOutReset mHwo
        For attempt = 1 To 20
            pending = False
            For i = 0 To LNX_AUDIO_BUFS - 1
                If mHdrBusy(i) Then
                    If waveOutUnprepareHeader(mHwo, mHdr(i), Len(mHdr(i))) = 0 Then
                        mHdrBusy(i) = False
                    Else
                        pending = True
                    End If
                End If
            Next i
            If Not pending Then Exit For
            Sleep 1
        Next attempt
        For attempt = 1 To 20
            If waveOutClose(mHwo) = 0 Then Exit For
            Sleep 1
        Next attempt
        mHwo = 0
    End If
    For i = 0 To LNX_AUDIO_BUFS - 1
        mHdrBusy(i) = False
    Next i
    gLnxAudioOK = False
    gAudioEnabled = False
    mStarted = False
    mNeedFade = False
End Sub

'================================================
' LnxSound_ErrorText
'================================================
Public Function LnxSound_ErrorText() As String
    Dim lCode As Long
    lCode = gLnxAudioLastError
    Select Case lCode
        Case 0: LnxSound_ErrorText = "No error"
        Case 2: LnxSound_ErrorText = "waveOut error 2: bad device ID"
        Case 4: LnxSound_ErrorText = "waveOut error 4: audio device already in use"
        Case 6: LnxSound_ErrorText = "waveOut error 6: no audio output device"
        Case 7: LnxSound_ErrorText = "waveOut error 7: out of memory"
        Case 8: LnxSound_ErrorText = "waveOut error 8: unsupported audio format"
        Case 32: LnxSound_ErrorText = "waveOut error 32: unsupported PCM format"
        Case 33: LnxSound_ErrorText = "waveOut error 33: buffers still playing"
        Case Else: LnxSound_ErrorText = "waveOut error " & CStr(lCode)
    End Select
End Function

'================================================
' LnxSound_SyncState
' Keeps core sample capture in lock-step with device/mute state. This is the
' only place gAudioEnabled changes during normal play. It performs no winmm
' calls, so it is safe from menu/hotkey handlers and the frame loop.
'================================================
Public Sub LnxSound_SyncState()
    Dim wantCapture As Boolean
    wantCapture = (gLnxAudioOK And gUseAudio And Not gMuted)
    If gAudioEnabled = wantCapture Then Exit Sub
    gAudioEnabled = wantCapture
    If wantCapture Then
        Mikie_AudioCaptureReset
    Else
        Mikie_AudioCaptureStop
    End If
    Audio_Clear
    mStarted = False
    mNeedFade = True
End Sub

'================================================
' LnxSound_Clear
' Drops audio not yet played (pause/reset/state load/menu). Device blocks
' already queued are left alone to drain and are reaped by LnxSound_Service;
' no blocking waveOutReset is issued on the interactive path.
'================================================
Public Sub LnxSound_Clear()
    Audio_Clear
    If gAudioEnabled Then
        Mikie_AudioCaptureReset
    Else
        Mikie_AudioCaptureStop
    End If
    mStarted = False
    mNeedFade = True
End Sub

'================================================
' LnxSound_Service
'================================================
Public Sub LnxSound_Service()
    Dim i       As Long
    Dim queued  As Long
    Dim maxRing As Long
    Dim excess  As Long
    Dim vol     As Long
    Dim rc      As Long
    If Not gLnxAudioOK Then Exit Sub
    If Not gUseAudio Then Exit Sub
    queued = 0
    For i = 0 To LNX_AUDIO_BUFS - 1
        If mHdrBusy(i) Then
            If (mHdr(i).dwFlags And WHDR_DONE) <> 0 Then
                If waveOutUnprepareHeader(mHwo, mHdr(i), Len(mHdr(i))) = 0 Then
                    mHdrBusy(i) = False
                Else
                    queued = queued + 1
                End If
            Else
                queued = queued + 1
            End If
        End If
    Next i
    LnxSound_SyncState
    If Not gAudioEnabled Then Exit Sub
    If mStarted And queued = 0 Then
        mStarted = False
        mNeedFade = True
        gLnxAudioUnderruns = SatAddLong(gLnxAudioUnderruns, 1)
    End If
    If Not mStarted Then
        If Audio_Available() < LNX_AUDIO_BUF_FRAMES * CUSHION_BUFS Then Exit Sub
        mStarted = True
        mNeedFade = True
    End If
    If queued < TARGET_BUFS Then
        If mNeedFade And Audio_Available() >= LNX_AUDIO_BUF_FRAMES Then
            Audio_FadeInHead
            mNeedFade = False
        End If
        vol = gMasterVolume
        If vol < 0 Then vol = 0
        If vol > 100 Then vol = 100
        For i = 0 To LNX_AUDIO_BUFS - 1
            If Not mHdrBusy(i) Then
                If queued >= TARGET_BUFS Then Exit For
                If Not Audio_FillWaveSlot(i, vol) Then Exit For
                mHdr(i).lpData = Audio_WaveSlotPtr(i)
                mHdr(i).dwBufferLength = LNX_AUDIO_BUF_FRAMES * 4
                mHdr(i).dwBytesRecorded = 0
                mHdr(i).dwUser = 0
                mHdr(i).dwFlags = 0
                mHdr(i).dwLoops = 0
                rc = waveOutPrepareHeader(mHwo, mHdr(i), Len(mHdr(i)))
                If rc = 0 Then
                    rc = waveOutWrite(mHwo, mHdr(i), Len(mHdr(i)))
                    If rc = 0 Then
                        mHdrBusy(i) = True
                        queued = queued + 1
                        gLnxAudioBlocks = SatAddLong(gLnxAudioBlocks, 1)
                    Else
                        If waveOutUnprepareHeader(mHwo, mHdr(i), Len(mHdr(i))) <> 0 Then
                            mHdrBusy(i) = True
                            queued = queued + 1
                        End If
                    End If
                End If
            End If
        Next i
    End If
    maxRing = LNX_AUDIO_BUF_FRAMES * MAX_RING_BUFS
    If Audio_Available() > maxRing Then
        excess = Audio_Available() - maxRing
        Audio_DropOldest excess
    End If
End Sub
