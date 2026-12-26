Attribute VB_Name = "modLnxMikey"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxMikey
' Purpose: Mikey timers, interrupt controller, UART, display timing, palette,
'          4-channel audio and I/O ports.
' Modeled on Handy (zlib licence, Copyright (c) 2004 K. Wilkins).
' ============================================================================

Private Const MIKIE_HUGE                   As Double = 1E+30
Private Const AUDIO_MIN_EVENT_CYCLES       As Long = 512
Private Const R_ATTEN_A                    As Long = &H40
Private Const R_MPAN                       As Long = &H44
Private Const R_MSTEREO                    As Long = &H50
Private Const R_INTRST                     As Long = &H80
Private Const R_INTSET                     As Long = &H81
Private Const R_MAGRDY0                    As Long = &H84
Private Const R_MAGRDY1                    As Long = &H85
Private Const R_AUDIN                      As Long = &H86
Private Const R_SYSCTL1                    As Long = &H87
Private Const R_MIKEYHREV                  As Long = &H88
Private Const R_MIKEYSREV                  As Long = &H89
Private Const R_IODIR                      As Long = &H8A
Private Const R_IODAT                      As Long = &H8B
Private Const R_SERCTL                     As Long = &H8C
Private Const R_SERDAT                     As Long = &H8D
Private Const R_SDONEACK                   As Long = &H90
Private Const R_CPUSLEEP                   As Long = &H91
Private Const R_DISPCTL                    As Long = &H92
Private Const R_PBKUP                      As Long = &H93
Private Const R_DISPADRL                   As Long = &H94
Private Const R_DISPADRH                   As Long = &H95
Private Const R_MTEST0                     As Long = &H9C
Private Const R_MTEST1                     As Long = &H9D
Private Const R_MTEST2                     As Long = &H9E
Private Const R_GREEN0                     As Long = &HA0
Private Const R_BLUERED0                   As Long = &HB0
Private Const R_DEBUG_DETECT               As Long = &H97
Private Const UART_MAX_RX_QUEUE            As Long = 32
Private Const UART_INACTIVE                As Long = -2147483647
Private Const UART_9600_BACKUP             As Long = 12
Private Const UART_CHAIN_EMPTY_LAG_CYCLES  As Long = 450
Private Const UART_CHAIN_TX_IRQ_LAG_CYCLES As Long = 220
Private Const AUDIO_LEVEL_SCALE            As Long = 64
Private Const LCD_DMA_BURST_CYCLES         As Long = 28
Private Const LCD_DMA_BURST_SPACING        As Double = 192#
Private Const LCD_DMA_BURSTS_PER_LINE      As Long = 10

Public mLcdDmaBurstsLeft                         As Long
Public mLcdDmaNextCycle                          As Double
Private mPow2(0 To 16)                           As Double
Private mParity(0 To 511)                        As Long
Private mTimBorrowPulse(0 To 7)                  As Long
Private mTimBkup(0 To 7)                         As Long
Private mTimReload(0 To 7)                       As Long
Private mTimEnable(0 To 7)                       As Long
Private mTimLink(0 To 7)                         As Long
Private mTimResetDone(0 To 7)                    As Boolean
Private mTimCurrent(0 To 7)                      As Long
Private mTimDone(0 To 7)                         As Long
Private mTimLastClock(0 To 7)                    As Long
Private mTimBorrowIn(0 To 7)                     As Long
Private mTimBorrowOut(0 To 7)                    As Long
Private mTimLastLinkCarry(0 To 7)                As Long
Private mTimLastCount(0 To 7)                    As Double
Private mTimNext(0 To 7)                         As Double
Private mAudBkup(0 To 3)                         As Long
Private mAudReload(0 To 3)                       As Long
Private mAudEnable(0 To 3)                       As Long
Private mAudLink(0 To 3)                         As Long
Private mAudCurrent(0 To 3)                      As Long
Private mAudDone(0 To 3)                         As Long
Private mAudClockPulse(0 To 3)                   As Boolean
Private mAudLastClock(0 To 3)                    As Long
Private mAudBorrowIn(0 To 3)                     As Long
Private mAudBorrowOut(0 To 3)                    As Long
Private mAudLastLinkCarry(0 To 3)                As Long
Private mAudLastCount(0 To 3)                    As Double
Private mAudNext(0 To 3)                         As Double
Private mAudVolume(0 To 3)                       As Long
Private mAudIntegrate(0 To 3)                    As Long
Private mAudWaveShaper(0 To 3)                   As Long
Private mAudOutput(0 To 3)                       As Long
Private mAudAtten(0 To 3)                        As Long
Private mStereo                                  As Long
Private mPan                                     As Long
Private mPalGreen(0 To 15)                       As Long
Private mPalRed(0 To 15)                         As Long
Private mPalBlue(0 To 15)                        As Long
Private mTimerStatusFlags                        As Long
Private mTimerInterruptMask                      As Long
Private mDisplayAddress                          As Long
Private mAudioInputComparator                    As Long
Private mIODAT                                   As Long
Private mIODIR                                   As Long
Private mIODAT_REST_SIGNAL                       As Long
Private mDISPCTL_DMAEnable                       As Long
Private mDISPCTL_Flip                            As Long
Private mDISPCTL_FourColour                      As Long
Private mDISPCTL_Colour                          As Long
Private mLynxLine                                As Long
Private mLynxLineDMACounter                      As Long
Private mLinePalRows                             As Long
Private mFramePalRows                            As Long
Private mFrameDisplayFlip                        As Long
Private mFrameValid                              As Long
Private mLinePalWork(0 To 1631)                  As Long
Private mLynxAddr                                As Long
Private mUartTxIrqEnable                         As Long
Private mUartRxIrqEnable                         As Long
Private mUartRxCountdown                         As Long
Private mUartTxCountdown                         As Long
Private mUartSendBreak                           As Long
Private mUartTxData                              As Long
Private mUartRxData                              As Long
Private mUartRxReady                             As Long
Private mUartParityEnable                        As Long
Private mUartParityEven                          As Long
Private mUartCablePresent                        As Long
Private mUartRxQueue(0 To UART_MAX_RX_QUEUE - 1) As Long
Private mUartRxInputPtr                          As Long
Private mUartRxOutputPtr                         As Long
Private mUartRxWaiting                           As Long
Private mUartRxFramingError                      As Long
Private mUartRxOverrunError                      As Long
Private mUartTxReady                             As Long
Private mUartTxEmpty                             As Long
Private mUartParErr                              As Long
Private mUartRxBreak                             As Long
Private mUartParBit                              As Long
Private mUartTxOpen                              As Long
Private mUartTxActive                            As Long
Private mUartTxHoldValid                         As Long
Private mUartTxHoldData                          As Long
Private mUartTxParBit                            As Long
Private mUartTxBitIndex                          As Long
Private mUartTxEmptyBits                         As Long
Private mUartTxReadyBits                         As Long
Private mUartTxStartedFromChain                  As Long
Private mUartTxEmptyCycles                       As Long
Private mUartTxStartBits                         As Long
Private mUartTxSuppressEof                       As Long
Private mUartPrescaler                           As Long
Private mUartRxqData(0 To 1)                     As Long
Private mUartRxqFlags(0 To 1)                    As Long
Private mUartRxqHead                             As Long
Private mUartRxqCount                            As Long
Private mUartLastRxCycle                         As Double
Private mUartTxWireBits                          As Long
Private mUartRxWireState                         As Long
Private mUartRxWireBit                           As Long
Private mUartRxWireData                          As Long
Private mUartRxWireParity                        As Long
Private mUartRxWireLink                          As Long
Private mUartStatusLagUntil                      As Double
Private mUartTxIrqLagUntil                       As Double
Private mAudioLevelL                             As Long
Private mAudioLevelR                             As Long
Private mAudioLastCycle                          As Double
Private mAudioAccCycles                          As Double
Private mAudioAccL                               As Double
Private mAudioAccR                               As Double
Private mAudioSampleClocks                       As Double
Private mAudioSampleInit                         As Boolean
Private mAudioDirty                              As Boolean

'================================================
' TimerSourceTarget
' Shared free-running timer source phases (Gearlynx hardware model).
'================================================
Private Function TimerSourceTarget(ByVal selector As Long) As Long
    Select Case selector
        Case 0: TimerSourceTarget = 1
        Case 1: TimerSourceTarget = 17
        Case 2: TimerSourceTarget = 56
        Case 3: TimerSourceTarget = 120
        Case 4: TimerSourceTarget = 120
        Case 5: TimerSourceTarget = 376
        Case Else: TimerSourceTarget = 897
    End Select
End Function

'================================================
' TimerSyncChannel
' Bring an enabled free-running timer's counter up to the current cycle so
' register reads/writes observe live countdown rather than the last borrow.
'================================================
Private Sub TimerSyncChannel(ByVal ch As Long)
    If ch = 2 Then Exit Sub
    If mTimEnable(ch) = 0 Or mTimLink(ch) = 7 Then Exit Sub
    mTimNext(ch) = gSystemCycleCount
    gNextTimerEvent = gSystemCycleCount
    Mikie_Update
End Sub

'================================================
' TimerAlignLastCount
' Align a timer channel's source-edge anchor so its first next edge lies on
' the shared free-running prescaler grid instead of restarting at enable.
'================================================
Private Sub TimerAlignLastCount(ByVal ch As Long, ByVal selector As Long, ByVal nowCycle As Double)
    Dim period As Long
    Dim phase  As Long
    Dim delta  As Long
    period = CLng(mPow2(4 + selector))
    phase = CLng(Int(nowCycle)) And (period - 1)
    delta = (TimerSourceTarget(selector) - phase) And (period - 1)
    If delta = 0 Then delta = period
    mTimLastCount(ch) = nowCycle - CDbl(period - delta)
End Sub

'================================================
' Mikie_Reset
'================================================
Public Sub Mikie_Reset()
    Dim i As Long
    mPow2(0) = 1#
    For i = 1 To 16
        mPow2(i) = mPow2(i - 1) * 2#
    Next i
    mParity(0) = 0
    For i = 1 To 511
        mParity(i) = mParity(i \ 2) Xor (i And 1)
    Next i
    mTimerStatusFlags = 0
    mTimerInterruptMask = 0
    mDisplayAddress = 0
    mAudioInputComparator = 0
    mLynxLine = 0
    mLynxLineDMACounter = 0
    mLinePalRows = 0
    mFramePalRows = 0
    mFrameDisplayFlip = 0
    mFrameValid = 0
    mLynxAddr = 0
    For i = 0 To 7
        mTimBkup(i) = 0
        mTimReload(i) = 0
        mTimEnable(i) = 0
        mTimLink(i) = 0
        mTimResetDone(i) = False
        mTimCurrent(i) = 0
        mTimDone(i) = 0
        mTimLastClock(i) = 0
        mTimBorrowIn(i) = 0
        mTimBorrowOut(i) = 0
        mTimLastLinkCarry(i) = 0
        mTimBorrowPulse(i) = 0
        mTimLastCount(i) = 0#
        mTimNext(i) = MIKIE_HUGE
    Next i
    For i = 0 To 3
        mAudBkup(i) = 0
        mAudReload(i) = 0
        mAudEnable(i) = 0
        mAudLink(i) = 0
        mAudCurrent(i) = 0
        mAudDone(i) = 0
        mAudLastClock(i) = 0
        mAudBorrowIn(i) = 0
        mAudBorrowOut(i) = 0
        mAudLastLinkCarry(i) = 0
        mAudLastCount(i) = 0#
        mAudNext(i) = MIKIE_HUGE
        mAudVolume(i) = 0
        mAudIntegrate(i) = 0
        mAudWaveShaper(i) = 0
        mAudOutput(i) = 0
        mAudAtten(i) = &HFF&
    Next i
    mStereo = 0
    mPan = 0
    For i = 0 To 15
        mPalGreen(i) = 0
        mPalRed(i) = 0
        mPalBlue(i) = 0
    Next i
    mIODAT = 0
    mIODIR = 0
    mIODAT_REST_SIGNAL = 0
    mDISPCTL_DMAEnable = 0
    mDISPCTL_Flip = 0
    mDISPCTL_FourColour = 0
    mDISPCTL_Colour = 0
    mUartTxIrqEnable = 0
    mUartRxIrqEnable = 0
    mUartTxCountdown = UART_INACTIVE
    mUartRxCountdown = UART_INACTIVE
    mUartRxInputPtr = 0
    mUartRxOutputPtr = 0
    mUartRxWaiting = 0
    mUartRxFramingError = 0
    mUartRxOverrunError = 0
    mUartSendBreak = 0
    mUartTxData = 0
    mUartRxData = 0
    mUartRxReady = 0
    mUartParityEnable = 0
    mUartParityEven = 0
    mUartCablePresent = 0
    mUartTxReady = 1
    mUartTxEmpty = 1
    mUartParErr = 0
    mUartRxBreak = 0
    mUartParBit = 0
    mUartTxOpen = 0
    mUartTxActive = 0
    mUartTxHoldValid = 0
    mUartTxHoldData = 0
    mUartTxParBit = 0
    mUartTxBitIndex = 0
    mUartTxEmptyBits = 0
    mUartTxReadyBits = 0
    mUartTxStartedFromChain = 0
    mUartTxEmptyCycles = 0
    mUartTxStartBits = 0
    mUartTxSuppressEof = 0
    mUartPrescaler = 0
    mUartRxqData(0) = 0: mUartRxqData(1) = 0
    mUartRxqFlags(0) = 0: mUartRxqFlags(1) = 0
    mUartRxqHead = 0
    mUartRxqCount = 0
    mUartLastRxCycle = 0#
    mUartTxWireBits = &H400&
    mUartRxWireState = 0
    mUartRxWireBit = 0
    mUartRxWireData = 0
    mUartRxWireParity = 0
    mUartRxWireLink = 0
    mUartStatusLagUntil = 0#
    mUartTxIrqLagUntil = 0#
    mAudioLevelL = 0
    mAudioLevelR = 0
    mAudioLastCycle = 0#
    mAudioAccCycles = 0#
    mAudioAccL = 0#
    mAudioAccR = 0#
    mAudioSampleClocks = CDbl(HANDY_SYSTEM_FREQ) / CDbl(LNX_AUDIO_RATE)
    mAudioSampleInit = False
    mAudioDirty = False
    mLcdDmaBurstsLeft = 0
    mLcdDmaNextCycle = 0#
End Sub

'================================================
' Mikie_PollLcdDmaStall
' Returns the LCD DMA bus-stall ticks that have become due since the last call.
'================================================
Public Function Mikie_PollLcdDmaStall() As Long
    Dim extra    As Long
    Dim nowCycle As Double
    Dim late     As Double
    nowCycle = gSystemCycleCount
    Do While mLcdDmaBurstsLeft > 0
        If nowCycle < mLcdDmaNextCycle Then Exit Do
        late = nowCycle - mLcdDmaNextCycle
        If late <= 256# Then extra = extra + LCD_DMA_BURST_CYCLES
        mLcdDmaBurstsLeft = mLcdDmaBurstsLeft - 1
        mLcdDmaNextCycle = mLcdDmaNextCycle + LCD_DMA_BURST_SPACING
    Loop
    Mikie_PollLcdDmaStall = extra
End Function

'================================================
' Mikie_AudioCaptureReset
' Restarts host sample capture at the current guest cycle, anchored to the
' current mixed channel levels. Never alters Mikey channel/timer state.
'================================================
Public Sub Mikie_AudioCaptureReset()
    mAudioAccCycles = 0#
    mAudioAccL = 0#
    mAudioAccR = 0#
    mAudioLastCycle = gSystemCycleCount
    Mikie_MixLevels mAudioLevelL, mAudioLevelR
    mAudioSampleInit = True
    mAudioDirty = False
End Sub

'================================================
' Mikie_AudioCaptureStop
' Stops capture without scheduling any samples. Used while muted/unavailable.
'================================================
Public Sub Mikie_AudioCaptureStop()
    mAudioAccCycles = 0#
    mAudioAccL = 0#
    mAudioAccR = 0#
    mAudioSampleInit = False
End Sub

'================================================
' Mikie_PaletteRed
'================================================
Public Function Mikie_PaletteRed(ByVal i As Long) As Long
    Mikie_PaletteRed = mPalRed(i And &HF&)
End Function

'================================================
' Mikie_PaletteGreen
'================================================
Public Function Mikie_PaletteGreen(ByVal i As Long) As Long
    Mikie_PaletteGreen = mPalGreen(i And &HF&)
End Function

'================================================
' Mikie_PaletteBlue
'================================================
Public Function Mikie_PaletteBlue(ByVal i As Long) As Long
    Mikie_PaletteBlue = mPalBlue(i And &HF&)
End Function

'================================================
' Mikie_DisplayAddress
'================================================
Public Function Mikie_DisplayAddress() As Long
    Mikie_DisplayAddress = mDisplayAddress
End Function

'================================================
' Mikie_DisplayFlip
'================================================
Public Function Mikie_DisplayFlip() As Boolean
    Mikie_DisplayFlip = (mDISPCTL_Flip <> 0)
End Function

'================================================
' Mikie_DisplayDmaEnabled
'================================================
Public Function Mikie_DisplayDmaEnabled() As Boolean
    Mikie_DisplayDmaEnabled = (mDISPCTL_DMAEnable <> 0)
End Function

'================================================
' Mikie_LinePaletteRows
'================================================
Public Function Mikie_LinePaletteRows() As Long
    Mikie_LinePaletteRows = mFramePalRows
End Function

'================================================
' Mikie_FrameDisplayFlip
'================================================
Public Function Mikie_FrameDisplayFlip() As Boolean
    If mFrameValid <> 0 Then
        Mikie_FrameDisplayFlip = (mFrameDisplayFlip <> 0)
    Else
        Mikie_FrameDisplayFlip = (mDISPCTL_Flip <> 0)
    End If
End Function

'================================================
' Mikie_AudInValue
'================================================
Public Function Mikie_AudInValue() As Boolean
    Mikie_AudInValue = ((mIODAT And &H10&) <> 0)
End Function

'================================================
' UartParityByte
'================================================
Private Function UartParityByte(ByVal value As Long) As Long
    UartParityByte = mParity(value And &HFF&)
End Function

'================================================
' UartRelevelIRQ
'================================================
Private Sub UartRelevelIRQ()
    If ((mUartTxIrqEnable <> 0) And (mUartTxReady <> 0)) Or ((mUartRxIrqEnable <> 0) And (mUartRxReady <> 0)) Then
        mTimerStatusFlags = mTimerStatusFlags Or &H10&
        gSystemIRQ = True
    End If
End Sub

'================================================
' UartStartStatusLag
'================================================
Private Sub UartStartStatusLag()
    If UART_CHAIN_EMPTY_LAG_CYCLES > 0 Then mUartStatusLagUntil = gSystemCycleCount + CDbl(UART_CHAIN_EMPTY_LAG_CYCLES)
End Sub

'================================================
' UartStartTxIrqLag
'================================================
Private Sub UartStartTxIrqLag()
    If UART_CHAIN_TX_IRQ_LAG_CYCLES > 0 And mTimBkup(4) = UART_9600_BACKUP Then
        mUartTxIrqLagUntil = gSystemCycleCount + CDbl(UART_CHAIN_TX_IRQ_LAG_CYCLES)
    End If
End Sub

'================================================
' UartUpdateStatusLag
'================================================
Private Sub UartUpdateStatusLag()
    If mUartStatusLagUntil > 0# Then
        If gSystemCycleCount >= mUartStatusLagUntil Then mUartStatusLagUntil = 0#
    End If
    If mUartTxIrqLagUntil > 0# Then
        If gSystemCycleCount >= mUartTxIrqLagUntil Then
            mUartTxIrqLagUntil = 0#
            UartRelevelIRQ
        End If
    End If
End Sub

'================================================
' UartRxReflectHead
'================================================
Private Sub UartRxReflectHead()
    Dim h     As Long
    Dim flags As Long
    If mUartRxqCount > 0 Then
        h = mUartRxqHead And 1
        flags = mUartRxqFlags(h)
        mUartRxData = mUartRxqData(h)
        mUartParBit = flags And 1
        mUartParErr = flags And 2
        mUartRxFramingError = flags And 4
        mUartRxBreak = flags And 8
        mUartRxReady = 1
    Else
        mUartRxReady = 0
    End If
End Sub

'================================================
' UartRxPush
'================================================
Private Sub UartRxPush(ByVal data As Long, ByVal parbit As Long, ByVal parerr As Long, ByVal framerr As Long, ByVal rxbreak As Long, ByVal source As Long)
    Dim flags As Long
    Dim room  As Boolean
    Dim slot  As Long
    data = data And &HFF&
    flags = 0
    If parbit <> 0 Then flags = flags Or 1
    If parerr <> 0 Then flags = flags Or 2
    If framerr <> 0 Then flags = flags Or 4
    If rxbreak <> 0 Then flags = flags Or 8
    room = (mUartRxqCount = 0) Or _
           ((mUartRxqCount = 1) And ((source <> 0) Or ((gSystemCycleCount - mUartLastRxCycle) >= 12800#)))
    If Not room Then mUartRxOverrunError = 1
    If room Then
        slot = (mUartRxqHead + mUartRxqCount) And 1
    Else
        slot = (mUartRxqHead + mUartRxqCount - 1) And 1
    End If
    mUartLastRxCycle = gSystemCycleCount
    mUartRxqData(slot) = data
    mUartRxqFlags(slot) = flags
    If room Then mUartRxqCount = mUartRxqCount + 1
    UartRxReflectHead
End Sub

'================================================
' UartWireLevel
'================================================
Private Function UartWireLevel() As Long
    Dim bit As Long
    If mUartSendBreak <> 0 Then
        UartWireLevel = 0
        Exit Function
    End If
    If mUartTxActive = 0 Or mUartTxStartBits > 0 Then
        UartWireLevel = 1
        Exit Function
    End If
    bit = mUartTxBitIndex
    If bit >= 11 Then
        UartWireLevel = 1
        Exit Function
    End If
    UartWireLevel = ShrU(mUartTxWireBits, bit) And 1
End Function

'================================================
' UartBeginFrame
'================================================
Private Sub UartBeginFrame(ByVal data As Long, ByVal chained As Boolean)
    Dim odd As Boolean
    Dim p   As Long
    mUartTxData = data And &HFF&
    mUartTxBitIndex = 0
    If mUartParityEnable <> 0 Then
        odd = (UartParityByte(mUartTxData) <> 0)
        If mUartParityEven <> 0 Then
            If odd Then p = 1 Else p = 0
        Else
            If odd Then p = 0 Else p = 1
        End If
    Else
        If mUartParityEven <> 0 Then p = 1 Else p = 0
    End If
    mUartTxParBit = p
    mUartTxWireBits = (mUartTxData * 2) Or (p * &H200&) Or &H400&
    mUartTxActive = 1
    mUartTxEmpty = 0
    mUartTxReady = 0
    mUartTxEmptyBits = 0
    mUartTxEmptyCycles = 0
    mUartTxStartedFromChain = 0
    mUartTxSuppressEof = 0
End Sub

'================================================
' UartReceiveWire
'================================================
Private Sub UartReceiveWire(ByVal level As Long, ByVal peerLow As Long)
    Dim bit       As Long
    Dim odd       As Boolean
    Dim wantEven  As Boolean
    Dim expected  As Long
    Dim parityErr As Long
    If mUartRxWireState = 0 Then
        If level = 0 Then
            mUartRxWireState = 1
            mUartRxWireBit = 0
            mUartRxWireData = 0
            mUartRxWireParity = 0
            mUartRxWireLink = peerLow
        End If
        Exit Sub
    End If
    If peerLow <> 0 Then mUartRxWireLink = 1
    If mUartRxWireState = 1 Then
        If level <> 0 Then
            bit = mUartRxWireBit
            If bit < 8 Then mUartRxWireData = mUartRxWireData Or Shl32(1, bit)
        End If
        mUartRxWireBit = mUartRxWireBit + 1
        If mUartRxWireBit >= 8 Then mUartRxWireState = 2
        Exit Sub
    End If
    If mUartRxWireState = 2 Then
        mUartRxWireParity = level
        mUartRxWireState = 3
        Exit Sub
    End If
    parityErr = 0
    If mUartParityEnable <> 0 Then
        odd = (UartParityByte(mUartRxWireData) <> 0)
        wantEven = (mUartParityEven <> 0)
        If wantEven Then
            If odd Then expected = 1 Else expected = 0
        Else
            If odd Then expected = 0 Else expected = 1
        End If
        If mUartRxWireParity <> expected Then parityErr = 1
    Else
        If mUartRxWireParity <> (mUartParityEven And 1) Then parityErr = 1
    End If
    UartRxPush mUartRxWireData, mUartRxWireParity, parityErr, IIfL2(level = 0, 1, 0), IIfL2((level = 0) And (mUartRxWireData = 0), 1, 0), IIfL2(mUartRxWireLink <> 0, 1, 0)
    UartRelevelIRQ
    mUartRxWireState = 0
End Sub

'================================================
' IIfL2
'================================================
Private Function IIfL2(ByVal cond As Boolean, ByVal a As Long, ByVal b As Long) As Long
    If cond Then IIfL2 = a Else IIfL2 = b
End Function

'================================================
' UartClock
' Called on every Timer 4 terminal borrow; divided by eight for UART bits.
'================================================
Private Sub UartClock()
    Dim localLevel As Long
    Dim nextData   As Long
    If mUartSendBreak <> 0 Then
        mUartTxEmpty = 0
        Exit Sub
    End If
    mUartPrescaler = (mUartPrescaler + 1) And 7
    If mUartPrescaler <> 0 Then Exit Sub
    localLevel = UartWireLevel()
    UartReceiveWire localLevel, 0
    If mUartTxActive = 0 Then
        If mUartTxHoldValid <> 0 Then
            If mUartTxReadyBits > 0 Then
                mUartTxReadyBits = mUartTxReadyBits - 1
                If mUartTxReadyBits <> 0 Then Exit Sub
            End If
            nextData = mUartTxHoldData
            mUartTxHoldValid = 0
            UartBeginFrame nextData, True
            mUartTxReady = 1
            mUartTxReadyBits = 0
            UartRelevelIRQ
            Exit Sub
        End If
        If mUartTxEmptyBits > 0 Then
            mUartTxEmptyBits = mUartTxEmptyBits - 1
            If mUartTxEmptyBits = 0 Then
                mUartTxEmpty = 1
                UartRelevelIRQ
            End If
        End If
        Exit Sub
    End If
    If mUartTxReady = 0 And mUartTxReadyBits > 0 Then
        mUartTxReadyBits = mUartTxReadyBits - 1
        If mUartTxReadyBits = 0 Then
            mUartTxReady = 1
            UartRelevelIRQ
        End If
    End If
    If mUartTxStartBits > 0 Then
        mUartTxStartBits = mUartTxStartBits - 1
        Exit Sub
    End If
    mUartTxBitIndex = mUartTxBitIndex + 1
    If mUartTxBitIndex >= 11 Then
        mUartTxActive = 0
        If mUartTxSuppressEof <> 0 Then mUartTxSuppressEof = 0
        If mUartTxHoldValid <> 0 Then
            nextData = mUartTxHoldData
            mUartTxHoldValid = 0
            UartBeginFrame nextData, True
            mUartTxReady = 1
            mUartTxReadyBits = 0
            mUartTxEmptyBits = 0
            mUartTxStartedFromChain = 1
            UartStartTxIrqLag
        Else
            mUartTxReady = 1
            If mUartTxStartedFromChain <> 0 Then
                mUartTxEmptyBits = 0
                mUartTxEmpty = 1
                UartStartStatusLag
            Else
                mUartTxEmptyBits = 1
                mUartTxEmpty = 0
            End If
            mUartTxEmptyCycles = 0
            mUartTxStartedFromChain = 0
        End If
        UartRelevelIRQ
    End If
End Sub

'================================================
' Mikie_GetLfsrNext
'================================================
Public Function Mikie_GetLfsrNext(ByVal current As Long) As Long
    Dim switches As Long
    Dim lfsr     As Long
    Dim taps     As Long
    Dim result   As Long
    switches = ShrU(current, 12) And &H1FF&
    lfsr = current And &HFFF&
    taps = ((lfsr \ 128) And 1) Or ((lfsr And &H3F&) * 2) Or ((lfsr And &HC00&) \ 8)
    result = 1 Xor mParity(switches And taps)
    Mikie_GetLfsrNext = (switches * &H1000&) Or ((lfsr * 2) And &HFFE&) Or result
End Function

'================================================
' Mikie_MixLevels
'================================================
Private Sub Mikie_MixLevels(ByRef curL As Long, ByRef curR As Long)
    Dim ch As Long
    curL = 0
    curR = 0
    For ch = 0 To 3
        If (mStereo And Shl32(1, 4 + ch)) = 0 Then
            If (mPan And Shl32(1, 4 + ch)) <> 0 Then
                curL = curL + ((mAudOutput(ch) * (mAudAtten(ch) And &HF0&)) \ 256)
            Else
                curL = curL + mAudOutput(ch)
            End If
        End If
        If (mStereo And Shl32(1, ch)) = 0 Then
            If (mPan And Shl32(1, ch)) <> 0 Then
                curR = curR + ((mAudOutput(ch) * (mAudAtten(ch) And &HF&)) \ 16)
            Else
                curR = curR + mAudOutput(ch)
            End If
        End If
    Next ch
End Sub

'================================================
' Mikie_AudioEmitWindow
'================================================
Private Sub Mikie_AudioEmitWindow(ByVal sampleClocks As Double)
    Dim outL As Long
    Dim outR As Long
    outL = CLng(Int((mAudioAccL / sampleClocks) * CDbl(AUDIO_LEVEL_SCALE) + 0.5))
    outR = CLng(Int((mAudioAccR / sampleClocks) * CDbl(AUDIO_LEVEL_SCALE) + 0.5))
    If outL > 32767 Then outL = 32767
    If outL < -32768 Then outL = -32768
    If outR > 32767 Then outR = 32767
    If outR < -32768 Then outR = -32768
    Audio_PushSample outL, outR
End Sub

'================================================
' Mikie_AudioAdvanceTo
' Advances sample capture to targetCycle at the current mixed level. The
' accumulator carries fractional cycles, so sample rate follows the 16 MHz
' clock exactly regardless of how often Mikey happens to call us.
'================================================
Private Sub Mikie_AudioAdvanceTo(ByVal targetCycle As Double)
    Dim sampleClocks As Double
    Dim elapsed      As Double
    Dim need         As Double
    Dim lvlL         As Double
    Dim lvlR         As Double
    Dim outL         As Long
    Dim outR         As Long
    Dim n            As Long
#If EMU_DEBUG Then
    gDbgSoundCalls = gDbgSoundCalls + 1
#End If
    If Not mAudioSampleInit Then
        mAudioLastCycle = targetCycle
        mAudioAccCycles = 0#
        mAudioAccL = 0#
        mAudioAccR = 0#
        Mikie_MixLevels mAudioLevelL, mAudioLevelR
        mAudioSampleInit = True
        Exit Sub
    End If
    If targetCycle <= mAudioLastCycle Then Exit Sub
    sampleClocks = mAudioSampleClocks
    elapsed = targetCycle - mAudioLastCycle
    mAudioLastCycle = targetCycle
    lvlL = CDbl(mAudioLevelL)
    lvlR = CDbl(mAudioLevelR)
    If mAudioAccCycles + elapsed < sampleClocks Then
        mAudioAccCycles = mAudioAccCycles + elapsed
        mAudioAccL = mAudioAccL + lvlL * elapsed
        mAudioAccR = mAudioAccR + lvlR * elapsed
        Exit Sub
    End If
    need = sampleClocks - mAudioAccCycles
    mAudioAccL = mAudioAccL + lvlL * need
    mAudioAccR = mAudioAccR + lvlR * need
    Mikie_AudioEmitWindow sampleClocks
    mAudioAccCycles = 0#
    mAudioAccL = 0#
    mAudioAccR = 0#
    elapsed = elapsed - need
    n = CLng(Int(elapsed / sampleClocks))
    If n > 0 Then
        outL = CLng(Int(lvlL * CDbl(AUDIO_LEVEL_SCALE) + 0.5))
        outR = CLng(Int(lvlR * CDbl(AUDIO_LEVEL_SCALE) + 0.5))
        If outL > 32767 Then outL = 32767
        If outL < -32768 Then outL = -32768
        If outR > 32767 Then outR = 32767
        If outR < -32768 Then outR = -32768
        Audio_FillSamples outL, outR, n
#If EMU_DEBUG Then
        gDbgSamples = gDbgSamples + n
#End If
        elapsed = elapsed - CDbl(n) * sampleClocks
    End If
    mAudioAccCycles = elapsed
    mAudioAccL = lvlL * elapsed
    mAudioAccR = lvlR * elapsed
End Sub

'================================================
' Mikie_UpdateSound
'================================================
Private Sub Mikie_UpdateSound()
    If Not gAudioEnabled Then
        mAudioDirty = False
        If mAudioSampleInit Then Mikie_AudioCaptureStop
        Exit Sub
    End If
    Mikie_AudioAdvanceTo gSystemCycleCount
    Mikie_MixLevels mAudioLevelL, mAudioLevelR
    mAudioDirty = False
End Sub

'================================================
' Mikie_AudioEndOfFrame
'================================================
Public Sub Mikie_AudioEndOfFrame()
    If Not gAudioEnabled Then
        If mAudioSampleInit Then Mikie_AudioCaptureStop
        Exit Sub
    End If
    Mikie_AudioAdvanceTo gSystemCycleCount
    Mikie_MixLevels mAudioLevelL, mAudioLevelR
End Sub

'================================================
' Mikie_DisplayRenderLine
'================================================
Private Function Mikie_DisplayRenderLine() As Long
    Dim workDone As Long
    Dim i        As Long
    Dim palBase  As Long
    If mDISPCTL_DMAEnable = 0 Then
        Mikie_DisplayRenderLine = 0
        Exit Function
    End If
    If (mTimerInterruptMask And &H1&) <> 0 Then
        mTimerStatusFlags = mTimerStatusFlags Or &H1&
        gSystemIRQ = True
    End If
    If mLynxLine = mTimBkup(2) - 2 Or mLynxLine = mTimBkup(2) - 3 Or mLynxLine = mTimBkup(2) - 4 Then
        mIODAT_REST_SIGNAL = 1
    Else
        mIODAT_REST_SIGNAL = 0
    End If
    If mLynxLine = (mTimBkup(2) - 3) Then
        If mDISPCTL_Flip <> 0 Then
            mLynxAddr = (mDisplayAddress And &HFFFC&) + 3
        Else
            mLynxAddr = mDisplayAddress And &HFFFC&
        End If
        mLynxLineDMACounter = HANDY_SCREEN_HEIGHT
        mLinePalRows = 0
    End If
    If mLynxLine <> 0 Then mLynxLine = mLynxLine - 1
    workDone = 0
    If mLynxLineDMACounter <> 0 Then
        Dim lineCycles   As Double
        Dim renderOffset As Double
        mLynxLineDMACounter = mLynxLineDMACounter - 1
        lineCycles = CDbl(mTimBkup(0) + 1) * mPow2(4 + mTimLink(0))
        renderOffset = lineCycles - 1920#
        If renderOffset < 0# Then renderOffset = 0#
        mLcdDmaBurstsLeft = LCD_DMA_BURSTS_PER_LINE
        mLcdDmaNextCycle = gSystemCycleCount + renderOffset + 12#
        If mLinePalRows < HANDY_SCREEN_HEIGHT Then
            palBase = mLinePalRows * 16
            For i = 0 To 15
                mLinePalWork(palBase + i) = mPalRed(i) * 17 * &H10000 + mPalGreen(i) * 17 * &H100& + mPalBlue(i) * 17
            Next i
            mLinePalRows = mLinePalRows + 1
        End If
    End If
    Mikie_DisplayRenderLine = workDone
End Function

'================================================
' Mikie_DisplayEndOfFrame
'================================================
Private Function Mikie_DisplayEndOfFrame() As Long
    Dim i        As Long
    Dim n        As Long
    Dim baseAddr As Long
    Dim srcAddr  As Long
    mLynxLineDMACounter = 0
    mLcdDmaBurstsLeft = 0
    mLynxLine = mTimBkup(2)
    n = mLinePalRows * 16
    If n > 0 Then
        For i = 0 To n - 1
            gLinePalDib(i) = mLinePalWork(i)
        Next i
    End If
    mFramePalRows = mLinePalRows
    If mDISPCTL_DMAEnable <> 0 Then
        baseAddr = mDisplayAddress And &HFFFC&
        srcAddr = (baseAddr - 80) And &HFFFF&
        n = 65536 - srcAddr
        If n > 8240 Then n = 8240
        CopyMemory gFrameRam(0), gRam(srcAddr), n
        If n < 8240 Then CopyMemory gFrameRam(n), gRam(0), 8240 - n
        mFrameDisplayFlip = mDISPCTL_Flip
        mFrameValid = 1
    End If
    If gCPUWakeupTime <> 0# Then
        gCPUWakeupTime = 0#
        gSystemCPUSleep = False
        gSystemCPUSleep_Saved = False
    End If
    If (mTimerInterruptMask And &H4&) <> 0 Then
        mTimerStatusFlags = mTimerStatusFlags Or &H4&
        gSystemIRQ = True
    End If
    If (Not gContinuousMode) And (mDISPCTL_DMAEnable <> 0) Then Video_CaptureFrameFromRam
    gScreenUpdateRequired = True
    Mikie_DisplayEndOfFrame = 0
End Function

'================================================
' Mikie_RebaseTimes
' Shifts all absolute Mikey cycle deadlines by the same epoch offset.
'================================================
Public Sub Mikie_RebaseTimes(ByVal dOffset As Double)
    Dim i As Long
    For i = 0 To 7
        mTimLastCount(i) = RebaseTime(mTimLastCount(i), dOffset)
        mTimNext(i) = RebaseTime(mTimNext(i), dOffset)
    Next i
    For i = 0 To 3
        mAudLastCount(i) = RebaseTime(mAudLastCount(i), dOffset)
        mAudNext(i) = RebaseTime(mAudNext(i), dOffset)
    Next i
    mAudioLastCycle = RebaseTime(mAudioLastCycle, dOffset)
    mUartStatusLagUntil = RebaseTime(mUartStatusLagUntil, dOffset)
    mUartTxIrqLagUntil = RebaseTime(mUartTxIrqLagUntil, dOffset)
    mUartLastRxCycle = RebaseTime(mUartLastRxCycle, dOffset)
    mLcdDmaNextCycle = RebaseTime(mLcdDmaNextCycle, dOffset)
End Sub

'================================================
' Mikie_Update
'================================================
Public Sub Mikie_Update()
    Dim divide         As Long
    Dim decval         As Long
    Dim tmp            As Double
    Dim mikieWorkDone  As Long
    Dim i              As Long
    Dim upstreamBorrow As Long
    gNextTimerEvent = MIKIE_HUGE
    UartUpdateStatusLag
    If gCPUWakeupTime <> 0# Then
        If gSystemCycleCount >= gCPUWakeupTime Then
            gSystemCPUSleep = False
            gSystemCPUSleep_Saved = False
            gCPUWakeupTime = 0#
        Else
            gNextTimerEvent = gCPUWakeupTime
        End If
    End If
    If mTimEnable(0) <> 0 Then
        If gSystemCycleCount >= mTimNext(0) Then
            divide = 4 + mTimLink(0)
            decval = CLng(Int((gSystemCycleCount - mTimLastCount(0)) / mPow2(divide)))
            If decval <> 0 Then
                mTimLastCount(0) = mTimLastCount(0) + CDbl(decval) * mPow2(divide)
                mTimCurrent(0) = Add32(mTimCurrent(0), -decval)
                If mTimCurrent(0) < 0 Then
                    mTimBorrowOut(0) = 1
                    mTimCurrent(0) = Add32(mTimCurrent(0), mTimBkup(0) + 1)
                    mTimDone(0) = 1
                    mikieWorkDone = mikieWorkDone + Mikie_DisplayRenderLine()
                Else
                    mTimBorrowOut(0) = 0
                End If
                mTimBorrowIn(0) = 1
            Else
                mTimBorrowIn(0) = 0
                mTimBorrowOut(0) = 0
            End If
            If mTimCurrent(0) < 0 Then
                tmp = gSystemCycleCount + 1#
            Else
                tmp = mTimLastCount(0) + CDbl(mTimCurrent(0) + 1) * mPow2(divide)
            End If
            mTimNext(0) = tmp
        Else
            mTimBorrowOut(0) = 0
            mTimBorrowIn(0) = 0
        End If
        If mTimNext(0) < gNextTimerEvent Then gNextTimerEvent = mTimNext(0)
    Else
        mTimNext(0) = MIKIE_HUGE
        mTimBorrowOut(0) = 0
        mTimBorrowIn(0) = 0
    End If
    If mTimEnable(2) = 0 Then
        mTimBorrowOut(2) = 0
    ElseIf mTimBorrowOut(0) <> 0 Then
        mTimLastLinkCarry(2) = 1
        mTimCurrent(2) = Add32(mTimCurrent(2), -1)
        If mTimCurrent(2) < 0 Then
            mTimBorrowOut(2) = 1
            mTimCurrent(2) = Add32(mTimCurrent(2), mTimBkup(2) + 1)
            mTimDone(2) = 1
            mikieWorkDone = mikieWorkDone + Mikie_DisplayEndOfFrame()
        Else
            mTimBorrowOut(2) = 0
        End If
        mTimBorrowIn(2) = 1
    Else
        mTimBorrowOut(2) = 0
        mTimBorrowIn(2) = 0
    End If
    If mTimEnable(4) = 0 Or (mTimReload(4) = 0 And mTimDone(4) <> 0 And Not mTimResetDone(4)) Then
        mTimNext(4) = MIKIE_HUGE
        mTimBorrowOut(4) = 0
    Else
        If gSystemCycleCount >= mTimNext(4) Then
            Dim t4Borrowed As Boolean
            Dim t4Stopped  As Boolean
            divide = 4 + mTimLink(4)
            decval = CLng(Int((gSystemCycleCount - mTimLastCount(4)) / mPow2(divide)))
            t4Borrowed = False
            t4Stopped = False
            If decval > 0 Then
                mTimLastCount(4) = mTimLastCount(4) + CDbl(decval) * mPow2(divide)
                Do While decval > 0 And Not t4Stopped
                    If mTimCurrent(4) > 0 Then
                        mTimCurrent(4) = mTimCurrent(4) - 1
                    Else
                        mTimBorrowOut(4) = 1
                        t4Borrowed = True
                        mTimDone(4) = 1
                        If mTimReload(4) <> 0 Then
                            mTimCurrent(4) = mTimBkup(4)
                        Else
                            mTimCurrent(4) = 0
                            t4Stopped = True
                        End If
                        UartClock
                        mTimBorrowIn(4) = 1
                    End If
                    decval = decval - 1
                Loop
            End If
            If Not t4Borrowed Then mTimBorrowOut(4) = 0
            If t4Stopped Then
                mTimNext(4) = MIKIE_HUGE
            Else
                mTimNext(4) = mTimLastCount(4) + CDbl(mTimCurrent(4) + 1) * mPow2(divide)
            End If
        End If
        If mTimNext(4) < gNextTimerEvent Then gNextTimerEvent = mTimNext(4)
    End If
    If ((mUartTxReady <> 0) And (mUartTxIrqEnable <> 0)) Or ((mUartRxReady <> 0) And (mUartRxIrqEnable <> 0)) Then
        mTimerStatusFlags = mTimerStatusFlags Or &H10&
        gSystemIRQ = True
    End If
    If mTimEnable(1) <> 0 And (mTimReload(1) <> 0 Or mTimDone(1) = 0 Or mTimResetDone(1)) Then
        If gSystemCycleCount >= mTimNext(1) Then
            decval = 0
            If mTimLink(1) <> 7 Then
                divide = 4 + mTimLink(1)
                decval = CLng(Int((gSystemCycleCount - mTimLastCount(1)) / mPow2(divide)))
            End If
            If decval <> 0 Then
                mTimLastCount(1) = mTimLastCount(1) + CDbl(decval) * mPow2(divide)
                mTimCurrent(1) = Add32(mTimCurrent(1), -decval)
                If mTimCurrent(1) < 0 Then
                    mTimBorrowOut(1) = 1
                    If (mTimerInterruptMask And &H2&) <> 0 Then
                        mTimerStatusFlags = mTimerStatusFlags Or &H2&
                        gSystemIRQ = True
                    End If
                    If mTimReload(1) <> 0 Then
                        mTimCurrent(1) = Add32(mTimCurrent(1), mTimBkup(1) + 1)
                    Else
                        mTimCurrent(1) = 0
                    End If
                    mTimDone(1) = 1
                Else
                    mTimBorrowOut(1) = 0
                End If
                mTimBorrowIn(1) = 1
            Else
                mTimBorrowIn(1) = 0
                mTimBorrowOut(1) = 0
            End If
            If mTimLink(1) <> 7 And (mTimReload(1) <> 0 Or mTimDone(1) = 0 Or mTimResetDone(1)) Then
                If mTimCurrent(1) < 0 Then
                    tmp = gSystemCycleCount + 1#
                Else
                    tmp = mTimLastCount(1) + CDbl(mTimCurrent(1) + 1) * mPow2(divide)
                End If
                mTimNext(1) = tmp
            Else
                mTimNext(1) = MIKIE_HUGE
            End If
        Else
            mTimBorrowOut(1) = 0
            mTimBorrowIn(1) = 0
        End If
        If mTimNext(1) < gNextTimerEvent Then gNextTimerEvent = mTimNext(1)
    Else
        mTimNext(1) = MIKIE_HUGE
        mTimBorrowOut(1) = 0
    End If
    Mikie_UpdateLinkedTimer 3, 1
    Mikie_UpdateLinkedTimer 5, 3
    Mikie_UpdateLinkedTimer 7, 5
    Mikie_UpdateTimer6
    For i = 0 To 3
        mAudClockPulse(i) = False
    Next i
    For i = 0 To 3
        If mAudEnable(i) <> 0 And (mAudReload(i) <> 0 Or mAudDone(i) = 0) Then
            If mAudLink(i) = 7 Then
                If i = 0 Then
                    upstreamBorrow = mTimBorrowOut(7)
                Else
                    upstreamBorrow = mAudBorrowOut(i - 1)
                End If
                If upstreamBorrow <> 0 Then
                    Mikie_UpdateAudioChannel i
                Else
                    mAudBorrowOut(i) = 0
                    mAudBorrowIn(i) = 0
                End If
            ElseIf gSystemCycleCount >= mAudNext(i) Then
                Mikie_UpdateAudioChannel i
            Else
                mAudBorrowOut(i) = 0
                mAudBorrowIn(i) = 0
            End If
            If mAudNext(i) < gNextTimerEvent Then gNextTimerEvent = mAudNext(i)
        Else
            mAudNext(i) = MIKIE_HUGE
            mAudBorrowOut(i) = 0
        End If
    Next i
    If mAudClockPulse(3) Then Mikie_ClockTimer1FromAudio
    If gAudioEnabled And (mAudioDirty Or Not mAudioSampleInit) Then Mikie_UpdateSound
    If mTimerStatusFlags <> 0 Then
        gSystemIRQ = True
    Else
        gSystemIRQ = False
    End If
    If gSystemIRQ And gSystemCPUSleep Then
        gSystemCPUSleep = False
        gSystemCPUSleep_Saved = False
    End If
    gSystemCycleCount = gSystemCycleCount + mikieWorkDone
End Sub

'================================================
' Mikie_UpdateTimer6
'================================================
Private Sub Mikie_UpdateTimer6()
    Dim divide As Long
    Dim decval As Long
    Dim tmp    As Double
    If mTimEnable(6) = 0 Or (mTimReload(6) = 0 And mTimDone(6) <> 0 And Not mTimResetDone(6)) Then
        mTimNext(6) = MIKIE_HUGE
        mTimBorrowOut(6) = 0
        Exit Sub
    End If
    If gSystemCycleCount < mTimNext(6) Then
        If mTimNext(6) < gNextTimerEvent Then gNextTimerEvent = mTimNext(6)
        Exit Sub
    End If
    divide = 4 + mTimLink(6)
    decval = CLng(Int((gSystemCycleCount - mTimLastCount(6)) / mPow2(divide)))
    If decval <> 0 Then
        mTimLastCount(6) = mTimLastCount(6) + CDbl(decval) * mPow2(divide)
        mTimCurrent(6) = Add32(mTimCurrent(6), -decval)
        If mTimCurrent(6) < 0 Then
            mTimBorrowOut(6) = 1
            If (mTimerInterruptMask And &H40&) <> 0 Then
                mTimerStatusFlags = mTimerStatusFlags Or &H40&
                gSystemIRQ = True
            End If
            If mTimReload(6) <> 0 Then
                mTimCurrent(6) = Add32(mTimCurrent(6), mTimBkup(6) + 1)
            Else
                mTimCurrent(6) = 0
            End If
            mTimDone(6) = 1
        Else
            mTimBorrowOut(6) = 0
        End If
        mTimBorrowIn(6) = 1
    Else
        mTimBorrowIn(6) = 0
        mTimBorrowOut(6) = 0
    End If
    If mTimReload(6) <> 0 Or mTimDone(6) = 0 Or mTimResetDone(6) Then
        If mTimCurrent(6) < 0 Then
            tmp = gSystemCycleCount + 1#
        Else
            tmp = mTimLastCount(6) + CDbl(mTimCurrent(6) + 1) * mPow2(divide)
        End If
        mTimNext(6) = tmp
        If tmp < gNextTimerEvent Then gNextTimerEvent = tmp
    Else
        mTimNext(6) = MIKIE_HUGE
    End If
End Sub

'================================================
' Mikie_UpdateLinkedTimer
'================================================
Private Sub Mikie_UpdateLinkedTimer(ByVal ch As Long, ByVal upstream As Long)
    Dim divide As Long
    Dim decval As Long
    Dim tmp    As Double
    If mTimEnable(ch) = 0 Or (mTimReload(ch) = 0 And mTimDone(ch) <> 0 And Not mTimResetDone(ch)) Then
        mTimNext(ch) = MIKIE_HUGE
        If mTimBorrowPulse(ch) <> 0 Then
            mTimBorrowOut(ch) = 1
            mTimBorrowPulse(ch) = 0
        Else
            mTimBorrowOut(ch) = 0
        End If
        Exit Sub
    End If
    If mTimBorrowPulse(ch) <> 0 Then
        mTimBorrowPulse(ch) = 0
        mTimBorrowOut(ch) = 1
        mTimBorrowIn(ch) = 1
        Exit Sub
    End If
    If mTimLink(ch) = 7 Then
        If mTimBorrowOut(upstream) = 0 Then
            mTimBorrowOut(ch) = 0
            mTimBorrowIn(ch) = 0
            mTimNext(ch) = MIKIE_HUGE
            Exit Sub
        End If
        decval = 1
        divide = 0
        mTimLastLinkCarry(ch) = 1
    Else
        If gSystemCycleCount < mTimNext(ch) Then
            mTimBorrowOut(ch) = 0
            mTimBorrowIn(ch) = 0
            If mTimNext(ch) < gNextTimerEvent Then gNextTimerEvent = mTimNext(ch)
            Exit Sub
        End If
        divide = 4 + mTimLink(ch)
        decval = CLng(Int((gSystemCycleCount - mTimLastCount(ch)) / mPow2(divide)))
    End If
    If decval <> 0 Then
        If mTimLink(ch) <> 7 Then
            mTimLastCount(ch) = mTimLastCount(ch) + CDbl(decval) * mPow2(divide)
        End If
        mTimCurrent(ch) = Add32(mTimCurrent(ch), -decval)
        If mTimCurrent(ch) < 0 Then
            mTimBorrowOut(ch) = 1
            If mTimLink(ch) <> 7 Then mTimLastClock(ch) = 4 Else mTimLastClock(ch) = 0
            If (mTimerInterruptMask And Shl32(1, ch)) <> 0 Then
                mTimerStatusFlags = mTimerStatusFlags Or Shl32(1, ch)
                gSystemIRQ = True
            End If
            If mTimReload(ch) <> 0 Then
                mTimCurrent(ch) = Add32(mTimCurrent(ch), mTimBkup(ch) + 1)
            Else
                mTimCurrent(ch) = 0
            End If
            mTimDone(ch) = 1
        Else
            mTimBorrowOut(ch) = 0
        End If
        mTimBorrowIn(ch) = 1
    Else
        mTimBorrowIn(ch) = 0
        mTimBorrowOut(ch) = 0
    End If
    If mTimLink(ch) <> 7 And (mTimReload(ch) <> 0 Or mTimDone(ch) = 0 Or mTimResetDone(ch)) Then
        If mTimCurrent(ch) < 0 Then
            tmp = gSystemCycleCount + 1#
        Else
            tmp = mTimLastCount(ch) + CDbl(mTimCurrent(ch) + 1) * mPow2(divide)
        End If
        mTimNext(ch) = tmp
        If tmp < gNextTimerEvent Then gNextTimerEvent = tmp
    Else
        mTimNext(ch) = MIKIE_HUGE
    End If
End Sub

'================================================
' Mikie_AudioChannelWrap
'================================================
Private Sub Mikie_AudioChannelWrap(ByVal ch As Long)
    Dim temp As Long
    mAudDone(ch) = 1
    If mAudBkup(ch) <> 0 Or mAudLink(ch) <> 0 Then
        mAudWaveShaper(ch) = Mikie_GetLfsrNext(mAudWaveShaper(ch))
    End If
    If mAudIntegrate(ch) <> 0 Then
        temp = mAudOutput(ch)
        If (mAudWaveShaper(ch) And 1) <> 0 Then
            temp = temp + mAudVolume(ch)
        Else
            temp = temp - mAudVolume(ch)
        End If
        If temp > 127 Then temp = 127
        If temp < -128 Then temp = -128
        mAudOutput(ch) = temp
    Else
        If (mAudWaveShaper(ch) And 1) <> 0 Then
            mAudOutput(ch) = mAudVolume(ch)
        Else
            mAudOutput(ch) = -mAudVolume(ch)
        End If
    End If
End Sub

'================================================
' Mikie_UpdateAudioChannel
'================================================
Private Sub Mikie_UpdateAudioChannel(ByVal ch As Long)
    Dim divide       As Long
    Dim decval       As Long
    Dim tmp          As Double
    Dim periodCycles As Double
    Dim prevBorrow   As Long
    Dim wraps        As Long
    Dim periodCount  As Long
    Dim w            As Long
    Dim lfsr         As Long
    Dim low          As Long
    Dim switches     As Long
    Dim taps         As Long
    Dim vol          As Long
    Dim outVal       As Long
    Dim oldOut       As Long
    Dim doLfsr       As Boolean
    If mAudEnable(ch) = 0 Or (mAudReload(ch) = 0 And mAudDone(ch) <> 0) Then
        mAudNext(ch) = MIKIE_HUGE
        mAudBorrowOut(ch) = 0
        Exit Sub
    End If
    oldOut = mAudOutput(ch)
    decval = 0
    divide = 0
    If mAudLink(ch) = 7 Then
        If ch > 0 Then
            prevBorrow = mAudBorrowOut(ch - 1)
        Else
            prevBorrow = mTimBorrowOut(7)
        End If
        If prevBorrow = 0 Then
            mAudBorrowOut(ch) = 0
            mAudNext(ch) = MIKIE_HUGE
            Exit Sub
        End If
        decval = 1
        mAudLastLinkCarry(ch) = prevBorrow
    Else
        divide = 4 + mAudLink(ch)
        decval = CLng(Int((gSystemCycleCount - mAudLastCount(ch)) / mPow2(divide)))
    End If
    If decval <> 0 Then
        If mAudLink(ch) <> 7 Then
            mAudLastCount(ch) = mAudLastCount(ch) + CDbl(decval) * mPow2(divide)
        End If
        mAudCurrent(ch) = Add32(mAudCurrent(ch), -decval)
        If mAudCurrent(ch) < 0 Then
            mAudBorrowOut(ch) = 1
            mAudClockPulse(ch) = True
            If mAudLink(ch) <> 7 Then mAudLastClock(ch) = 4 Else mAudLastClock(ch) = 0
            If mAudReload(ch) <> 0 Then
                periodCount = mAudBkup(ch) + 1
                wraps = (-mAudCurrent(ch) + periodCount - 1) \ periodCount
                If wraps < 1 Then wraps = 1
                If wraps > 200000 Then wraps = 200000
                mAudCurrent(ch) = Add32(mAudCurrent(ch), wraps * periodCount)
                mAudDone(ch) = 1
                doLfsr = (mAudBkup(ch) <> 0 Or mAudLink(ch) <> 0)
                vol = mAudVolume(ch)
                If doLfsr Then
                    lfsr = mAudWaveShaper(ch)
                    switches = ShrU(lfsr, 12) And &H1FF&
                    low = lfsr And &HFFF&
                    If mAudIntegrate(ch) <> 0 Then
                        outVal = mAudOutput(ch)
                        For w = 1 To wraps
                            taps = ((low \ 128) And 1) Or ((low And &H3F&) * 2) Or ((low And &HC00&) \ 8)
                            low = ((low * 2) And &HFFE&) Or (1 Xor mParity(switches And taps))
                            If (low And 1) <> 0 Then
                                outVal = outVal + vol
                            Else
                                outVal = outVal - vol
                            End If
                            If outVal > 127 Then outVal = 127
                            If outVal < -128 Then outVal = -128
                        Next w
                        mAudOutput(ch) = outVal
                    Else
                        For w = 1 To wraps
                            taps = ((low \ 128) And 1) Or ((low And &H3F&) * 2) Or ((low And &HC00&) \ 8)
                            low = ((low * 2) And &HFFE&) Or (1 Xor mParity(switches And taps))
                        Next w
                        If (low And 1) <> 0 Then mAudOutput(ch) = vol Else mAudOutput(ch) = -vol
                    End If
                    mAudWaveShaper(ch) = (switches * &H1000&) Or low
                Else
                    If (mAudWaveShaper(ch) And 1) <> 0 Then mAudOutput(ch) = vol Else mAudOutput(ch) = -vol
                End If
            Else
                mAudCurrent(ch) = 0
                Mikie_AudioChannelWrap ch
            End If
        Else
            mAudBorrowOut(ch) = 0
        End If
        mAudBorrowIn(ch) = 1
    Else
        mAudBorrowIn(ch) = 0
        mAudBorrowOut(ch) = 0
    End If
    If mAudOutput(ch) <> oldOut Then mAudioDirty = True
    If mAudLink(ch) <> 7 And (mAudReload(ch) <> 0 Or mAudDone(ch) = 0) Then
        If mAudCurrent(ch) < 0 Then
            periodCycles = 1#
        Else
            periodCycles = CDbl(mAudCurrent(ch) + 1) * mPow2(divide)
        End If
        If periodCycles < CDbl(AUDIO_MIN_EVENT_CYCLES) Then periodCycles = CDbl(AUDIO_MIN_EVENT_CYCLES)
        tmp = gSystemCycleCount + periodCycles
        mAudNext(ch) = tmp
        If tmp < gNextTimerEvent Then gNextTimerEvent = tmp
    Else
        mAudNext(ch) = MIKIE_HUGE
    End If
End Sub

'================================================
' Mikie_ClockTimer1FromAudio
' Timer 1 can be clocked by Audio channel 3 (linking value 7). Audio channels
' run after Timer 1 in the flat update, so propagate that borrow afterwards.
'================================================
Private Sub Mikie_ClockTimer1FromAudio()
    If mTimEnable(1) = 0 Or mTimLink(1) <> 7 Then Exit Sub
    If mTimReload(1) = 0 And mTimDone(1) <> 0 And Not mTimResetDone(1) Then Exit Sub
    mTimCurrent(1) = Add32(mTimCurrent(1), -1)
    If mTimCurrent(1) < 0 Then
        If (mTimerInterruptMask And &H2&) <> 0 Then
            mTimerStatusFlags = mTimerStatusFlags Or &H2&
            gSystemIRQ = True
        End If
        If mTimReload(1) <> 0 Then
            mTimCurrent(1) = Add32(mTimCurrent(1), mTimBkup(1) + 1)
        Else
            mTimCurrent(1) = 0
        End If
        mTimDone(1) = 1
    End If
    mTimBorrowOut(1) = 0
    mTimBorrowIn(1) = 0
End Sub

'================================================
' Mikie_Poke
'================================================
Public Sub Mikie_Poke(ByVal addr As Long, ByVal value As Long)
    Dim r          As Long
    Dim ch         As Long
    Dim off        As Long
    Dim data       As Long
    Dim tmp        As Long
    Dim waitCycles As Long
    Dim phase16    As Long
    data = value And &HFF&
    r = addr And &HFF&
    If r <= &H1F& Then
        ch = r \ 4
        off = r And 3
        phase16 = CLng(gSystemCycleCount - Int(gSystemCycleCount / 16#) * 16#)
        waitCycles = (ch - phase16) And &HF&
        gSystemCycleCount = gSystemCycleCount + waitCycles
        Select Case off
            Case 0
                mTimBkup(ch) = data
            Case 1
                TimerSyncChannel ch
                If ch <> 4 Then
                    mTimerInterruptMask = mTimerInterruptMask And (Shl32(1, ch) Xor &HFF&)
                    If (data And &H80&) <> 0 Then mTimerInterruptMask = mTimerInterruptMask Or Shl32(1, ch)
                End If
                mTimReload(ch) = data And &H10&
                mTimEnable(ch) = data And &H8&
                mTimLink(ch) = data And 7
                mTimResetDone(ch) = ((data And &H40&) <> 0)
                If (data And &H40&) <> 0 Then mTimDone(ch) = 0
                If ch <> 2 And mTimLink(ch) < 7 Then
                    TimerAlignLastCount ch, mTimLink(ch), gSystemCycleCount
                End If
                mTimNext(ch) = gSystemCycleCount
                gNextTimerEvent = gSystemCycleCount
            Case 2
                TimerSyncChannel ch
                mTimCurrent(ch) = data
                mTimNext(ch) = gSystemCycleCount
                gNextTimerEvent = gSystemCycleCount
            Case 3
                TimerSyncChannel ch
                If (mTimBorrowIn(ch) And 2) = 0 And (data And 2) <> 0 Then
                    If mTimCurrent(ch) > 0 Then
                        mTimCurrent(ch) = mTimCurrent(ch) - 1
                    Else
                        If mTimReload(ch) <> 0 Then
                            mTimCurrent(ch) = mTimBkup(ch)
                        Else
                            mTimCurrent(ch) = 0
                        End If
                        mTimBorrowPulse(ch) = 1
                    End If
                End If
                mTimDone(ch) = data And &H8&
                mTimLastClock(ch) = 0
                mTimBorrowIn(ch) = 0
                mTimBorrowOut(ch) = 0
                mTimNext(ch) = gSystemCycleCount
                gNextTimerEvent = gSystemCycleCount
        End Select
        Exit Sub
    End If
    If r >= &H20& And r <= &H3F& Then
        ch = (r - &H20&) \ 8
        off = r And 7
        Select Case off
            Case 0
                mAudVolume(ch) = Signed8(data)
            Case 1
                mAudWaveShaper(ch) = (mAudWaveShaper(ch) And &H1FFF&) Or Shl32(data, 13)
            Case 2
                mAudOutput(ch) = Signed8(data)
            Case 3
                mAudWaveShaper(ch) = (mAudWaveShaper(ch) And &H1FFF00) Or data
            Case 4
                If mAudBkup(ch) = 0 And data <> 0 Then
                    mAudLastCount(ch) = gSystemCycleCount
                    gNextTimerEvent = gSystemCycleCount
                End If
                mAudBkup(ch) = data
            Case 5
                mAudReload(ch) = data And &H10&
                mAudEnable(ch) = data And &H8&
                mAudLink(ch) = data And 7
                mAudIntegrate(ch) = data And &H20&
                If (data And &H40&) <> 0 Then mAudDone(ch) = 0
                mAudWaveShaper(ch) = mAudWaveShaper(ch) And &H1FEFFF
                If (data And &H80&) <> 0 Then mAudWaveShaper(ch) = mAudWaveShaper(ch) Or &H1000&
                If (data And &H48&) <> 0 Then
                    mAudLastCount(ch) = gSystemCycleCount
                    gNextTimerEvent = gSystemCycleCount
                End If
            Case 6
                mAudCurrent(ch) = data
            Case 7
                If (mAudBorrowIn(ch) And 2) = 0 And (data And 2) <> 0 Then
                    If mAudCurrent(ch) > 0 Then
                        mAudCurrent(ch) = mAudCurrent(ch) - 1
                    Else
                        mAudDone(ch) = 1
                        If mAudReload(ch) <> 0 Then
                            mAudCurrent(ch) = mAudBkup(ch) + 1
                        Else
                            mAudCurrent(ch) = 0
                        End If
                    End If
                End If
                mAudWaveShaper(ch) = (mAudWaveShaper(ch) And &H1FF0FF) Or ((data And &HF0&) * 16)
                mAudDone(ch) = data And &H8&
                mAudBorrowIn(ch) = 0
                mAudBorrowOut(ch) = 0
                mAudLastClock(ch) = 0
        End Select
        mAudNext(ch) = gSystemCycleCount
        gNextTimerEvent = gSystemCycleCount
        mAudioDirty = True
        Mikie_UpdateSound
        Exit Sub
    End If
    Select Case r
        Case R_ATTEN_A To R_MPAN
            If r <= &H43& Then
                mAudAtten(r - R_ATTEN_A) = data
            Else
                mPan = data
            End If
            mAudioDirty = True
            Mikie_UpdateSound
        Case R_MSTEREO
            mStereo = data
            mAudioDirty = True
            Mikie_UpdateSound
        Case R_INTRST
            mTimerStatusFlags = mTimerStatusFlags And (data Xor &HFF&)
            UartRelevelIRQ
            gNextTimerEvent = gSystemCycleCount
            gSystemIRQ = ((mTimerStatusFlags And mTimerInterruptMask) <> 0)
        Case R_INTSET
            mTimerStatusFlags = mTimerStatusFlags Or data
            gSystemIRQ = ((mTimerStatusFlags And mTimerInterruptMask) <> 0)
            gNextTimerEvent = gSystemCycleCount
        Case R_SYSCTL1
            If (data And 2) = 0 Then
                Emu_PowerDownReset
                gSystemHalt = True
            End If
            Cart_AddressStrobe (data And 1) <> 0
            Eeprom_ProcessCounter gCartCounter
        Case R_MIKEYSREV
        Case R_IODIR
            mIODIR = data
            Eeprom_ProcessIO mIODIR, mIODAT
        Case R_IODAT
            mIODAT = data
            gCartAddrData = ((mIODAT And 2) <> 0)
            If (mIODIR And &H10&) <> 0 Then gCartWriteEnable1 = ((mIODAT And &H10&) <> 0)
            Eeprom_ProcessIO mIODIR, mIODAT
        Case R_SERCTL
            Dim wasTxBrk As Boolean
            wasTxBrk = (mUartSendBreak <> 0)
            If (data And &H80&) <> 0 Then mUartTxIrqEnable = 1 Else mUartTxIrqEnable = 0
            If (data And &H40&) <> 0 Then mUartRxIrqEnable = 1 Else mUartRxIrqEnable = 0
            If (data And &H10&) <> 0 Then mUartParityEnable = 1 Else mUartParityEnable = 0
            If (data And &H4&) <> 0 Then mUartTxOpen = 1 Else mUartTxOpen = 0
            If (data And &H2&) <> 0 Then mUartSendBreak = 1 Else mUartSendBreak = 0
            If (data And &H1&) <> 0 Then mUartParityEven = 1 Else mUartParityEven = 0
            If (data And &H8&) <> 0 Then
                mUartParErr = 0
                mUartRxFramingError = 0
                mUartRxOverrunError = 0
                mUartRxBreak = 0
            End If
            If mUartSendBreak <> 0 Then
                mUartTxEmpty = 0
                mUartTxReady = 0
            Else
                If wasTxBrk And (mUartTxActive = 0) And (mUartTxHoldValid <> 0) Then
                    mUartTxReadyBits = 2
                ElseIf (mUartTxActive = 0) And (mUartTxHoldValid = 0) Then
                    mUartTxEmpty = 1
                    mUartTxReady = 1
                End If
            End If
            UartRelevelIRQ
        Case R_SERDAT
            If (mUartTxActive = 0) And (mUartSendBreak = 0) Then
                UartBeginFrame data, False
                mUartTxStartBits = 1
                mUartTxReadyBits = 2
                mUartTxStartedFromChain = 0
            Else
                mUartTxHoldData = data
                mUartTxHoldValid = 1
                mUartTxReady = 0
                mUartTxEmpty = 0
                If (mUartSendBreak <> 0) And (mUartTxActive <> 0) Then mUartTxSuppressEof = 1
            End If
            UartRelevelIRQ
        Case R_SDONEACK
        Case R_CPUSLEEP
            tmp = Suzy_PaintSprites()
            gCPUWakeupTime = gSystemCycleCount + CDbl(tmp)
            gSystemCPUSleep = True
        Case R_DISPCTL
            mDISPCTL_DMAEnable = data And 1
            mDISPCTL_Flip = data And 2
            mDISPCTL_FourColour = data And 4
            mDISPCTL_Colour = data And 8
        Case R_PBKUP
        Case R_DISPADRL
            mDisplayAddress = (mDisplayAddress And &HFF00&) Or data
        Case R_DISPADRH
            mDisplayAddress = (mDisplayAddress And &HFF&) Or (data * &H100&)
        Case R_MTEST0, R_MTEST1, R_MTEST2
        Case R_DEBUG_DETECT
        Case R_GREEN0 To R_GREEN0 + 15
            mPalGreen(r And &HF&) = data And &HF&
        Case R_BLUERED0 To R_BLUERED0 + 15
            mPalBlue(r And &HF&) = ShrU(data, 4) And &HF&
            mPalRed(r And &HF&) = data And &HF&
        Case Else
    End Select
End Sub

'================================================
' Mikie_Peek
'================================================
Public Function Mikie_Peek(ByVal addr As Long) As Long
    Dim r          As Long
    Dim ch         As Long
    Dim off        As Long
    Dim retval     As Long
    Dim waitCycles As Long
    Dim phase16    As Long
    r = addr And &HFF&
    If r <= &H1F& Then
        ch = r \ 4
        off = r And 3
        phase16 = CLng(gSystemCycleCount - Int(gSystemCycleCount / 16#) * 16#)
        waitCycles = (ch - phase16) And &HF&
        gSystemCycleCount = gSystemCycleCount + waitCycles
        Select Case off
            Case 0
                Mikie_Peek = mTimBkup(ch) And &HFF&
            Case 1
                retval = 0
                If ch <> 4 Then
                    If (mTimerInterruptMask And Shl32(1, ch)) <> 0 Then retval = retval Or &H80&
                End If
                If mTimReload(ch) <> 0 Then retval = retval Or &H10&
                If mTimEnable(ch) <> 0 Then retval = retval Or &H8&
                retval = retval Or mTimLink(ch)
                Mikie_Peek = retval
            Case 2
                If ch <> 2 And mTimEnable(ch) <> 0 And mTimLink(ch) <> 7 Then
                    TimerSyncChannel ch
                Else
                    Mikie_Update
                End If
                Mikie_Peek = mTimCurrent(ch) And &HFF&
            Case 3
                retval = 0
                If mTimDone(ch) <> 0 Then retval = retval Or &H8&
                If mTimLastClock(ch) <> 0 Then retval = retval Or &H4&
                If mTimBorrowIn(ch) <> 0 Then retval = retval Or &H2&
                If mTimBorrowOut(ch) <> 0 Then retval = retval Or &H1&
                Mikie_Peek = retval
        End Select
        Exit Function
    End If
    If r >= &H20& And r <= &H3F& Then
        ch = (r - &H20&) \ 8
        off = r And 7
        Select Case off
            Case 0
                Mikie_Peek = mAudVolume(ch) And &HFF&
            Case 1
                Mikie_Peek = ShrU(mAudWaveShaper(ch), 13) And &HFF&
            Case 2
                Mikie_Peek = mAudOutput(ch) And &HFF&
            Case 3
                Mikie_Peek = mAudWaveShaper(ch) And &HFF&
            Case 4
                Mikie_Peek = mAudBkup(ch) And &HFF&
            Case 5
                retval = 0
                If mAudIntegrate(ch) <> 0 Then retval = retval Or &H20&
                If mAudReload(ch) <> 0 Then retval = retval Or &H10&
                If mAudEnable(ch) <> 0 Then retval = retval Or &H8&
                If (mAudWaveShaper(ch) And &H1000&) <> 0 Then retval = retval Or &H80&
                retval = retval Or mAudLink(ch)
                Mikie_Peek = retval
            Case 6
                Mikie_Peek = mAudCurrent(ch) And &HFF&
            Case 7
                retval = 0
                If mAudDone(ch) <> 0 Then retval = retval Or &H8&
                If mAudLastClock(ch) <> 0 Then retval = retval Or &H4&
                retval = retval Or ShrU(mAudWaveShaper(ch), 4) And &HF0&
                Mikie_Peek = retval
        End Select
        Exit Function
    End If
    Select Case r
        Case R_ATTEN_A To R_ATTEN_A + 3
            Mikie_Peek = mAudAtten(r - R_ATTEN_A) And &HFF&
        Case R_MPAN
            Mikie_Peek = mPan And &HFF&
        Case R_MSTEREO
            Mikie_Peek = mStereo And &HFF&
        Case R_SERCTL
            UartUpdateStatusLag
            retval = 0
            If mUartTxReady <> 0 Then retval = retval Or &H80&
            If mUartRxReady <> 0 Then retval = retval Or &H40&
            If (mUartTxEmpty <> 0) And (mUartStatusLagUntil <= 0#) Then retval = retval Or &H20&
            If mUartParErr <> 0 Then retval = retval Or &H10&
            If mUartRxOverrunError <> 0 Then retval = retval Or &H8&
            If mUartRxFramingError <> 0 Then retval = retval Or &H4&
            If mUartRxBreak <> 0 Then retval = retval Or &H2&
            If mUartParBit <> 0 Then retval = retval Or &H1&
            Mikie_Peek = retval
        Case R_SERDAT
            retval = mUartRxData And &HFF&
            If mUartRxqCount > 0 Then
                mUartRxqHead = mUartRxqHead Xor 1
                mUartRxqCount = mUartRxqCount - 1
            End If
            UartRxReflectHead
            UartRelevelIRQ
            Mikie_Peek = retval
        Case R_IODAT
            retval = 0
            If Eeprom_Available() Then
                Eeprom_ProcessBusy
                If (mIODIR And &H10&) <> 0 Then
                    retval = retval Or (mIODAT And &H10&)
                Else
                    If Eeprom_OutputBit() Then retval = retval Or &H10&
                End If
            Else
                retval = retval Or (mIODAT And &H10&)
            End If
            If (mIODIR And &H8&) <> 0 Then
                If Not ((mIODAT And &H8&) <> 0 And mIODAT_REST_SIGNAL <> 0) Then retval = retval Or &H8&
            End If
            If (mIODIR And &H4&) <> 0 Then
                retval = retval Or (mIODAT And &H4&)
            Else
                If mUartCablePresent <> 0 Then retval = retval Or &H4&
            End If
            If (mIODIR And &H2&) <> 0 Then retval = retval Or (mIODAT And &H2&)
            If (mIODIR And &H1&) <> 0 Then
                retval = retval Or (mIODAT And &H1&)
            Else
                retval = retval Or &H1&
            End If
            Mikie_Peek = retval
        Case R_INTRST, R_INTSET
            UartUpdateStatusLag
            retval = mTimerStatusFlags And &HFF&
            If ((retval And &H10&) <> 0) And (mUartTxIrqLagUntil > 0#) Then retval = retval And &HEF&
            Mikie_Peek = retval
        Case R_MAGRDY0, R_MAGRDY1
            Mikie_Peek = 0
        Case R_AUDIN
            Mikie_Peek = &H80&
        Case R_MIKEYHREV
            Mikie_Peek = &H1&
        Case R_GREEN0 To R_GREEN0 + 15
            Mikie_Peek = mPalGreen(r And &HF&)
        Case R_BLUERED0 To R_BLUERED0 + 15
            Mikie_Peek = (mPalRed(r And &HF&) Or (mPalBlue(r And &HF&) * 16)) And &HFF&
        Case R_DISPADRL
            Mikie_Peek = mDisplayAddress And &HFF&
        Case R_DISPADRH
            Mikie_Peek = ShrU(mDisplayAddress, 8) And &HFF&
        Case R_DISPCTL, R_SYSCTL1, R_MIKEYSREV, R_IODIR, R_SDONEACK, R_CPUSLEEP, R_PBKUP, R_MTEST0, R_MTEST1, R_MTEST2
            Mikie_Peek = 0
        Case R_DEBUG_DETECT
            Mikie_Peek = 0
        Case Else
            Mikie_Peek = &HFF&
    End Select
End Function

'================================================
' Mikie_StatePut
'================================================
Public Sub Mikie_StatePut(ByVal f As Long)
    Dim i As Long
    Put #f, , mTimerStatusFlags
    Put #f, , mTimerInterruptMask
    Put #f, , mDisplayAddress
    Put #f, , mAudioInputComparator
    Put #f, , mIODAT
    Put #f, , mIODIR
    Put #f, , mIODAT_REST_SIGNAL
    Put #f, , mDISPCTL_DMAEnable
    Put #f, , mDISPCTL_Flip
    Put #f, , mDISPCTL_FourColour
    Put #f, , mDISPCTL_Colour
    Put #f, , mLynxLine
    Put #f, , mLynxLineDMACounter
    Put #f, , mLynxAddr
    Put #f, , mStereo
    Put #f, , mPan
    For i = 0 To 15
        Put #f, , mPalGreen(i)
        Put #f, , mPalRed(i)
        Put #f, , mPalBlue(i)
    Next i
    For i = 0 To 7
        Put #f, , mTimBkup(i)
        Put #f, , mTimReload(i)
        Put #f, , mTimEnable(i)
        Put #f, , mTimLink(i)
        Put #f, , mTimCurrent(i)
        Put #f, , mTimDone(i)
        Put #f, , mTimLastClock(i)
        Put #f, , mTimBorrowIn(i)
        Put #f, , mTimBorrowOut(i)
        Put #f, , mTimLastLinkCarry(i)
        Put #f, , mTimLastCount(i)
        Put #f, , mTimNext(i)
    Next i
    For i = 0 To 3
        Put #f, , mAudBkup(i)
        Put #f, , mAudReload(i)
        Put #f, , mAudEnable(i)
        Put #f, , mAudLink(i)
        Put #f, , mAudCurrent(i)
        Put #f, , mAudDone(i)
        Put #f, , mAudLastClock(i)
        Put #f, , mAudBorrowIn(i)
        Put #f, , mAudBorrowOut(i)
        Put #f, , mAudLastLinkCarry(i)
        Put #f, , mAudLastCount(i)
        Put #f, , mAudNext(i)
        Put #f, , mAudVolume(i)
        Put #f, , mAudIntegrate(i)
        Put #f, , mAudWaveShaper(i)
        Put #f, , mAudOutput(i)
        Put #f, , mAudAtten(i)
    Next i
    Put #f, , mUartTxIrqEnable
    Put #f, , mUartRxIrqEnable
    Put #f, , mUartRxCountdown
    Put #f, , mUartTxCountdown
    Put #f, , mUartSendBreak
    Put #f, , mUartTxData
    Put #f, , mUartRxData
    Put #f, , mUartRxReady
    Put #f, , mUartParityEnable
    Put #f, , mUartParityEven
    Put #f, , mUartCablePresent
    Put #f, , mUartRxInputPtr
    Put #f, , mUartRxOutputPtr
    Put #f, , mUartRxWaiting
    Put #f, , mUartRxFramingError
    Put #f, , mUartRxOverrunError
    For i = 0 To UART_MAX_RX_QUEUE - 1
        Put #f, , mUartRxQueue(i)
    Next i
    For i = 0 To 7
        Put #f, , mTimResetDone(i)
    Next i
    Put #f, , mAudioLevelL
    Put #f, , mAudioLevelR
    Put #f, , mAudioLastCycle
    Put #f, , mAudioAccCycles
    Put #f, , mAudioAccL
    Put #f, , mAudioAccR
    Put #f, , mAudioSampleInit
End Sub

'================================================
' Mikie_StateGet
'================================================
Public Function Mikie_StateGet(ByVal f As Long) As Boolean
    Dim i As Long
    Get #f, , mTimerStatusFlags
    Get #f, , mTimerInterruptMask
    Get #f, , mDisplayAddress
    Get #f, , mAudioInputComparator
    Get #f, , mIODAT
    Get #f, , mIODIR
    Get #f, , mIODAT_REST_SIGNAL
    Get #f, , mDISPCTL_DMAEnable
    Get #f, , mDISPCTL_Flip
    Get #f, , mDISPCTL_FourColour
    Get #f, , mDISPCTL_Colour
    Get #f, , mLynxLine
    Get #f, , mLynxLineDMACounter
    Get #f, , mLynxAddr
    Get #f, , mStereo
    Get #f, , mPan
    For i = 0 To 15
        Get #f, , mPalGreen(i)
        Get #f, , mPalRed(i)
        Get #f, , mPalBlue(i)
    Next i
    For i = 0 To 7
        Get #f, , mTimBkup(i)
        Get #f, , mTimReload(i)
        Get #f, , mTimEnable(i)
        Get #f, , mTimLink(i)
        Get #f, , mTimCurrent(i)
        Get #f, , mTimDone(i)
        Get #f, , mTimLastClock(i)
        Get #f, , mTimBorrowIn(i)
        Get #f, , mTimBorrowOut(i)
        Get #f, , mTimLastLinkCarry(i)
        Get #f, , mTimLastCount(i)
        Get #f, , mTimNext(i)
    Next i
    For i = 0 To 3
        Get #f, , mAudBkup(i)
        Get #f, , mAudReload(i)
        Get #f, , mAudEnable(i)
        Get #f, , mAudLink(i)
        Get #f, , mAudCurrent(i)
        Get #f, , mAudDone(i)
        Get #f, , mAudLastClock(i)
        Get #f, , mAudBorrowIn(i)
        Get #f, , mAudBorrowOut(i)
        Get #f, , mAudLastLinkCarry(i)
        Get #f, , mAudLastCount(i)
        Get #f, , mAudNext(i)
        Get #f, , mAudVolume(i)
        Get #f, , mAudIntegrate(i)
        Get #f, , mAudWaveShaper(i)
        Get #f, , mAudOutput(i)
        Get #f, , mAudAtten(i)
    Next i
    Get #f, , mUartTxIrqEnable
    Get #f, , mUartRxIrqEnable
    Get #f, , mUartRxCountdown
    Get #f, , mUartTxCountdown
    Get #f, , mUartSendBreak
    Get #f, , mUartTxData
    Get #f, , mUartRxData
    Get #f, , mUartRxReady
    Get #f, , mUartParityEnable
    Get #f, , mUartParityEven
    Get #f, , mUartCablePresent
    Get #f, , mUartRxInputPtr
    Get #f, , mUartRxOutputPtr
    Get #f, , mUartRxWaiting
    Get #f, , mUartRxFramingError
    Get #f, , mUartRxOverrunError
    For i = 0 To UART_MAX_RX_QUEUE - 1
        Get #f, , mUartRxQueue(i)
    Next i
    For i = 0 To 7
        Get #f, , mTimResetDone(i)
    Next i
    Get #f, , mAudioLevelL
    Get #f, , mAudioLevelR
    Get #f, , mAudioLastCycle
    Get #f, , mAudioAccCycles
    Get #f, , mAudioAccL
    Get #f, , mAudioAccR
    Get #f, , mAudioSampleInit
    Mikie_StateGet = True
End Function
