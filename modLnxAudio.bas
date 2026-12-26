Attribute VB_Name = "modLnxAudio"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxAudio
' Purpose: Stereo sample ring and offline WAV writer shared by headless/GUI.
' ============================================================================

Public Const LNX_AUDIO_BUFS       As Long = 10
Public Const LNX_AUDIO_BUF_FRAMES As Long = 256
Private Const AUDIO_RING_SIZE     As Long = 1048576
Private Const AUDIO_FADE_FRAMES   As Long = 88
Private Const AUDIO_FILL_TEMPLATE As Long = 1024

Private mRingL(0 To AUDIO_RING_SIZE - 1)                             As Integer
Private mRingR(0 To AUDIO_RING_SIZE - 1)                             As Integer
Private mHead                                                        As Long
Private mTail                                                        As Long
Private mCount                                                       As Long
Private mTotalPushed                                                 As Long
Private mTotalDropped                                                As Long
Private mLastConsumedL                                               As Integer
Private mLastConsumedR                                               As Integer
Private mFillL(0 To AUDIO_FILL_TEMPLATE - 1)                         As Integer
Private mFillR(0 To AUDIO_FILL_TEMPLATE - 1)                         As Integer
Private mFillLVal                                                    As Long
Private mFillRVal                                                    As Long
Private mFillLReady                                                  As Boolean
Private mFillRReady                                                  As Boolean
Private mWaveBuf(0 To LNX_AUDIO_BUFS * LNX_AUDIO_BUF_FRAMES * 2 - 1) As Integer
Private mVolLut(0 To 65535)                                          As Integer
Private mVolLutVolume                                                As Long
Private mVolLutReady                                                 As Boolean

'================================================
' Audio_Reset
'================================================
Public Sub Audio_Reset()
    mHead = 0
    mTail = 0
    mCount = 0
    mTotalPushed = 0
    mTotalDropped = 0
    mLastConsumedL = 0
    mLastConsumedR = 0
End Sub

'================================================
' Audio_PushSample
'================================================
Public Sub Audio_PushSample(ByVal lVal As Long, ByVal rVal As Long)
    Dim idx As Long
    If lVal > 32767 Then lVal = 32767
    If lVal < -32768 Then lVal = -32768
    If rVal > 32767 Then rVal = 32767
    If rVal < -32768 Then rVal = -32768
    If mTotalPushed < 2147483647 Then
        mTotalPushed = mTotalPushed + 1
    End If
    If mCount >= AUDIO_RING_SIZE Then
        If mTotalDropped < 2147483647 Then
            mTotalDropped = mTotalDropped + 1
        End If
        Exit Sub
    End If
    idx = mTail
    mRingL(idx) = CInt(lVal)
    mRingR(idx) = CInt(rVal)
    mTail = (mTail + 1) And (AUDIO_RING_SIZE - 1)
    mCount = mCount + 1
End Sub

'================================================
' Audio_FillSamples
' Fast path for a constant-level run of core samples (silence, or time
' between channel output transitions). Fills contiguous ring spans directly.
'================================================
Public Sub Audio_FillSamples(ByVal lVal As Long, ByVal rVal As Long, ByVal lCount As Long)
    Dim i         As Long
    Dim chunk     As Long
    Dim piece     As Long
    Dim freeCount As Long
    Dim sl        As Integer
    Dim sr        As Integer
    If lCount <= 0 Then Exit Sub
    If lVal > 32767 Then lVal = 32767
    If lVal < -32768 Then lVal = -32768
    If rVal > 32767 Then rVal = 32767
    If rVal < -32768 Then rVal = -32768
    sl = CInt(lVal)
    sr = CInt(rVal)
    mTotalPushed = SatAddLong(mTotalPushed, lCount)
    If (Not mFillLReady) Or mFillLVal <> sl Then
        For i = 0 To AUDIO_FILL_TEMPLATE - 1
            mFillL(i) = sl
        Next i
        mFillLVal = sl
        mFillLReady = True
    End If
    If (Not mFillRReady) Or mFillRVal <> sr Then
        For i = 0 To AUDIO_FILL_TEMPLATE - 1
            mFillR(i) = sr
        Next i
        mFillRVal = sr
        mFillRReady = True
    End If
    freeCount = AUDIO_RING_SIZE - mCount
    Do While lCount > 0 And freeCount > 0
        chunk = AUDIO_RING_SIZE - mTail
        If chunk > lCount Then chunk = lCount
        If chunk > freeCount Then chunk = freeCount
        Do While chunk > 0
            piece = chunk
            If piece > AUDIO_FILL_TEMPLATE Then piece = AUDIO_FILL_TEMPLATE
            CopyMemory ByVal VarPtr(mRingL(mTail)), mFillL(0), piece * 2
            CopyMemory ByVal VarPtr(mRingR(mTail)), mFillR(0), piece * 2
            mTail = (mTail + piece) And (AUDIO_RING_SIZE - 1)
            mCount = mCount + piece
            chunk = chunk - piece
            lCount = lCount - piece
            freeCount = freeCount - piece
        Loop
    Loop
    If lCount > 0 Then
        mTotalDropped = SatAddLong(mTotalDropped, lCount)
    End If
End Sub

'================================================
' BuildVolumeLut
'================================================
Private Sub BuildVolumeLut(ByVal lVolume As Long)
    Dim i As Long
    For i = 0 To 32767
        mVolLut(i) = CInt((i * lVolume) \ 100)
        mVolLut(i + 32768) = CInt(((i - 32768) * lVolume) \ 100)
    Next i
    mVolLutVolume = lVolume
    mVolLutReady = True
End Sub

'================================================
' Audio_WaveSlotPtr
' Address of a host waveOut staging slot. Slot i owns exactly
' LNX_AUDIO_BUF_FRAMES stereo 16-bit frames starting here.
'================================================
Public Function Audio_WaveSlotPtr(ByVal lSlot As Long) As Long
    Audio_WaveSlotPtr = Add32(VarPtr(mWaveBuf(0)), lSlot * LNX_AUDIO_BUF_FRAMES * 4)
End Function

'================================================
' Audio_FillWaveSlot
' Fills one complete staging slot directly in this module, applying master
' volume, and consumes those frames from the ring. Returns False (consuming
' nothing) if a full block is not available or the slot index is invalid.
'================================================
Public Function Audio_FillWaveSlot(ByVal lSlot As Long, ByVal lVolume As Long) As Boolean
    Dim base As Long
    Dim i    As Long
    Dim idx  As Long
    Dim l    As Long
    Dim r    As Long
    If lSlot < 0 Or lSlot >= LNX_AUDIO_BUFS Then Exit Function
    If mCount < LNX_AUDIO_BUF_FRAMES Then Exit Function
    If lVolume < 0 Then lVolume = 0
    If lVolume > 100 Then lVolume = 100
    base = lSlot * LNX_AUDIO_BUF_FRAMES * 2
    idx = mHead
    If lVolume >= 100 Then
        For i = 0 To LNX_AUDIO_BUF_FRAMES - 1
            mWaveBuf(base + i * 2) = mRingL(idx)
            mWaveBuf(base + i * 2 + 1) = mRingR(idx)
            idx = (idx + 1) And (AUDIO_RING_SIZE - 1)
        Next i
    Else
        If (Not mVolLutReady) Or mVolLutVolume <> lVolume Then BuildVolumeLut lVolume
        For i = 0 To LNX_AUDIO_BUF_FRAMES - 1
            l = mRingL(idx) And &HFFFF&
            r = mRingR(idx) And &HFFFF&
            mWaveBuf(base + i * 2) = mVolLut(l)
            mWaveBuf(base + i * 2 + 1) = mVolLut(r)
            idx = (idx + 1) And (AUDIO_RING_SIZE - 1)
        Next i
    End If
    mLastConsumedL = mRingL((idx + AUDIO_RING_SIZE - 1) And (AUDIO_RING_SIZE - 1))
    mLastConsumedR = mRingR((idx + AUDIO_RING_SIZE - 1) And (AUDIO_RING_SIZE - 1))
    mHead = idx
    mCount = mCount - LNX_AUDIO_BUF_FRAMES
    Audio_FillWaveSlot = True
End Function

'================================================
' Audio_Available
'================================================
Public Function Audio_Available() As Long
    Audio_Available = mCount
End Function

'================================================
' Audio_ApplyFadeHead
' Blends the head of the ring from a previous sample value into the queued
' waveform, so a trimmed backlog or stream restart does not produce a click.
'================================================
Private Sub Audio_ApplyFadeHead(ByVal prevL As Long, ByVal prevR As Long, ByVal lFrames As Long)
    Dim fade  As Long
    Dim i     As Long
    Dim pos   As Long
    Dim offL  As Long
    Dim offR  As Long
    Dim lValL As Long
    Dim lValR As Long
    If mCount <= 0 Then Exit Sub
    fade = lFrames
    If fade > AUDIO_FADE_FRAMES Then fade = AUDIO_FADE_FRAMES
    If fade > mCount Then fade = mCount
    If fade <= 0 Then Exit Sub
    offL = prevL - CLng(mRingL(mHead))
    offR = prevR - CLng(mRingR(mHead))
    For i = 0 To fade - 1
        pos = (mHead + i) And (AUDIO_RING_SIZE - 1)
        lValL = CLng(mRingL(pos)) + (offL * (fade - 1 - i)) \ fade
        lValR = CLng(mRingR(pos)) + (offR * (fade - 1 - i)) \ fade
        If lValL > 32767 Then
            lValL = 32767
        End If
        If lValL < -32768 Then
            lValL = -32768
        End If
        If lValR > 32767 Then
            lValR = 32767
        End If
        If lValR < -32768 Then
            lValR = -32768
        End If
        mRingL(pos) = CInt(lValL)
        mRingR(pos) = CInt(lValR)
    Next i
End Sub

'================================================
' Audio_FadeInHead
'================================================
Public Sub Audio_FadeInHead()
    Audio_ApplyFadeHead 0, 0, AUDIO_FADE_FRAMES
End Sub

'================================================
' Audio_DropOldest
' Discards the oldest unqueued samples. Used only to bound latency after a
' host stall; the new head is faded from the last played sample so trimming
' does not click. Returns the number actually dropped.
'================================================
Public Function Audio_DropOldest(ByVal lCount As Long) As Long
    If lCount <= 0 Or mCount <= 0 Then Exit Function
    If lCount > mCount Then lCount = mCount
    mHead = (mHead + lCount) And (AUDIO_RING_SIZE - 1)
    mCount = mCount - lCount
    Audio_ApplyFadeHead CLng(mLastConsumedL), CLng(mLastConsumedR), AUDIO_FADE_FRAMES
    Audio_DropOldest = lCount
End Function

'================================================
' Audio_ReadSample
'================================================
Public Function Audio_ReadSample(ByRef lVal As Long, ByRef rVal As Long) As Boolean
    If mCount <= 0 Then
        Audio_ReadSample = False
        Exit Function
    End If
    lVal = mRingL(mHead)
    rVal = mRingR(mHead)
    mLastConsumedL = mRingL(mHead)
    mLastConsumedR = mRingR(mHead)
    mHead = (mHead + 1) And (AUDIO_RING_SIZE - 1)
    mCount = mCount - 1
    Audio_ReadSample = True
End Function

'================================================
' Audio_Clear
'================================================
Public Function Audio_Clear() As Long
    Dim lDropped As Long
    lDropped = mCount
    mHead = 0
    mTail = 0
    mCount = 0
    mLastConsumedL = 0
    mLastConsumedR = 0
    Audio_Clear = lDropped
End Function

'================================================
' Audio_TotalPushed
'================================================
Public Function Audio_TotalPushed() As Long
    Audio_TotalPushed = mTotalPushed
End Function

'================================================
' Audio_TotalDropped
'================================================
Public Function Audio_TotalDropped() As Long
    Audio_TotalDropped = mTotalDropped
End Function

#If EMU_DEBUG Then
'================================================
' Audio_TestSetTotals
' Headless test hook for validating counter saturation.
'================================================
Public Sub Audio_TestSetTotals(ByVal lPushed As Long, ByVal lDropped As Long)
    mTotalPushed = lPushed
    mTotalDropped = lDropped
End Sub

'================================================
' Audio_WriteWav
'================================================
Public Function Audio_WriteWav(ByVal sPath As String, ByVal lMaxFrames As Long) As Long
    On Error GoTo Fail
    Dim lFile      As Long
    Dim lFrames    As Long
    Dim lDataBytes As Long
    Dim l          As Long
    Dim r          As Long
    Dim pos        As Long
    Dim aBuf()     As Byte
    Dim lWritten   As Long
    lFrames = mCount
    If lMaxFrames > 0 And lFrames > lMaxFrames Then lFrames = lMaxFrames
    lDataBytes = lFrames * 4
    ReDim aBuf(0 To 44 + lDataBytes - 1)
    PutAscii aBuf, 0, "RIFF"
    PutLongLE aBuf, 4, 36 + lDataBytes
    PutAscii aBuf, 8, "WAVEfmt "
    PutLongLE aBuf, 16, 16
    PutWordLE aBuf, 20, 1
    PutWordLE aBuf, 22, 2
    PutLongLE aBuf, 24, LNX_AUDIO_RATE
    PutLongLE aBuf, 28, LNX_AUDIO_RATE * 4
    PutWordLE aBuf, 32, 4
    PutWordLE aBuf, 34, 16
    PutAscii aBuf, 36, "data"
    PutLongLE aBuf, 40, lDataBytes
    pos = 44
    For lWritten = 1 To lFrames
        If Not Audio_ReadSample(l, r) Then Exit For
        PutWordLE aBuf, pos, l And &HFFFF&
        PutWordLE aBuf, pos + 2, r And &HFFFF&
        pos = pos + 4
    Next lWritten
    lFile = FreeFile
    Open sPath For Binary Access Write As #lFile
    Put #lFile, 1, aBuf
    Close #lFile
    Audio_WriteWav = lFrames
    Exit Function
Fail:
    On Error Resume Next
    Close #lFile
    On Error GoTo 0
    Audio_WriteWav = -1
End Function

'================================================
' PutAscii
'================================================
Private Sub PutAscii(ByRef aBuf() As Byte, ByVal pos As Long, ByVal s As String)
    Dim i As Long
    For i = 1 To Len(s)
        aBuf(pos + i - 1) = Asc(Mid$(s, i, 1)) And &HFF&
    Next i
End Sub

'================================================
' PutWordLE
'================================================
Private Sub PutWordLE(ByRef aBuf() As Byte, ByVal pos As Long, ByVal v As Long)
    aBuf(pos) = v And &HFF&
    aBuf(pos + 1) = ShrU(v, 8) And &HFF&
End Sub

'================================================
' PutLongLE
'================================================
Private Sub PutLongLE(ByRef aBuf() As Byte, ByVal pos As Long, ByVal v As Long)
    aBuf(pos) = v And &HFF&
    aBuf(pos + 1) = ShrU(v, 8) And &HFF&
    aBuf(pos + 2) = ShrU(v, 16) And &HFF&
    aBuf(pos + 3) = ShrU(v, 24) And &HFF&
End Sub
#End If
