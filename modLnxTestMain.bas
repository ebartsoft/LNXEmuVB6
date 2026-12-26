Attribute VB_Name = "modLnxTestMain"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxTestMain
' Purpose: Headless test and diagnostic driver (no forms, no UI).
' ============================================================================

Private mArgName()  As String
Private mArgValue() As String
Private mArgCount   As Long
Private mPressCount As Long
Private mEeCs       As Long
Private mInputFails As Long

'================================================
' Main
'================================================
Public Sub Main()
    Dim sOut           As String
    Dim sCart          As String
    Dim sBios          As String
    Dim lFrames        As Long
    Dim sReport        As String
    Dim sErr           As String
    Dim lFrame         As Long
    Dim lOk            As Boolean
    Dim sPpm           As String
    Dim sBmp           As String
    Dim sWav           As String
    Dim t0             As Long
    Dim lElapsed       As Long
    Dim lAudioFrames   As Long
    Dim sMode          As String
    Dim bStateTest     As Boolean
    Dim lFirstFrames   As Long
    Dim sStatePath     As String
    Dim sHashA         As String
    Dim sHashB         As String
    Dim sHashC         As String
    Dim lPcAfterLoad   As Long
    Dim dCycAfterLoad  As Double
    Dim lCapFrames     As Long
    Dim lCapA          As Long
    Dim lCapB          As Long
    Dim lDiff          As Long
    Dim sTraceDiff     As String
    Dim dNextSaved     As Double
    Dim dCycSaved      As Double
    Dim dIrqSaved      As Boolean
    Dim dNextAfterLoad As Double
    Dim dCycAfterLoad2 As Double
    Dim bIrqAfterLoad  As Boolean
    Dim lxSaved        As Long
    Dim laSaved        As Long
    Dim lySaved        As Long
    Dim lspSaved       As Long
    Dim lxAfter        As Long
    Dim laAfter        As Long
    Dim lyAfter        As Long
    Dim lspAfter       As Long
    Dim sRamBefore     As String
    Dim sRamAfter      As String
    On Error GoTo Fatal
    ParseArgs
    sOut = ArgGet("out", "")
    sMode = ArgGet("mode", "")
    If sMode = "cputest" Then
        RunCpuTest sOut
        Exit Sub
    End If
    If sMode = "uitest" Then
        RunUiTest sOut
        Exit Sub
    End If
    If sMode = "eetest" Then
        RunEeTest sOut
        Exit Sub
    End If
    If sMode = "inputtest" Then
        RunInputTest sOut
        Exit Sub
    End If
    If sMode = "soundtest" Then
        RunSoundTest sOut
        Exit Sub
    End If
    If sMode = "cycletest" Then
        RunCycleTest sOut
        Exit Sub
    End If
    If sMode = "audiotest" Then
        RunAudioTest sOut
        Exit Sub
    End If
    sCart = ArgGet("cart", "")
    If Len(sCart) = 0 Then sCart = ArgPos(0)
    sBios = ArgGet("bios", "")
    lFrames = ArgLong("frames", 120)
    sPpm = ArgGet("ppm", "")
    sBmp = ArgGet("bmp", "")
    sWav = ArgGet("wav", "")
    gTestMode = False
    gAudioEnabled = True
    gDebugTrace = (Len(ArgGet("trace", "")) > 0)
    Audio_Reset
    Bus_InitMemory
    Mikie_Reset
    Suzy_Reset
    Cpu_Init
    sReport = ""
    If Not Bios_LoadSelected(sBios, "", sErr) Then
        sReport = "STATUS=BIOS_ERROR" & vbCrLf & "ERROR=" & sErr & vbCrLf
        WriteReport sOut, sReport
        Exit Sub
    End If
    If Len(sCart) = 0 Then
        sReport = "STATUS=NO_CART" & vbCrLf
        WriteReport sOut, sReport
        Exit Sub
    End If
    If Not Emu_LoadCart(sCart, sErr) Then
        sReport = "STATUS=LOAD_ERROR" & vbCrLf & "ERROR=" & sErr & vbCrLf
        WriteReport sOut, sReport
        Exit Sub
    End If
    If Len(ArgGet("eep", "")) > 0 Then Eeprom_SetSavePath ArgGet("eep", "")
    gRotationMode = ArgLong("rot", -1)
    ApplyPressSchedule
    gProfMikie = 0#: gProfCpu = 0#: gProfSuzy = 0#: gProfVideo = 0#: gProfAudio = 0#
    gDbgMikieCalls = 0: gDbgSoundCalls = 0: gDbgSamples = 0
    gDbgJoyReads = 0: gDbgJoyNonZero = 0: gDbgJoyLast = 0
    bStateTest = ArgHas("statetest")
    sStatePath = ArgGet("state", "tests\state.tmp")
    lFirstFrames = ArgLong("firstframes", lFrames \ 2)
    lCapFrames = ArgLong("captrace", 0)
    gTraceCapOn = False
    t0 = timeGetTime()
    lOk = True
    If bStateTest Then
        For lFrame = 1 To lFirstFrames
            If Not Emu_RunFrame() Then lOk = False: Exit For
            ApplyInputForFrame lFrame
        Next lFrame
        If Not Lnx_StateSave(sStatePath) Then lOk = False
        dNextSaved = gNextTimerEvent
        dCycSaved = gSystemCycleCount
        dIrqSaved = gSystemIRQ
        lxSaved = Cpu_X
        laSaved = Cpu_A
        lySaved = Cpu_Y
        lspSaved = Cpu_SP
        sRamBefore = Hex8(gRam(Cpu_PC)) & Hex8(gRam((Cpu_PC + 1) And &HFFFF&)) & Hex8(gRam((Cpu_PC + 2) And &HFFFF&)) & Hex8(gRam((Cpu_PC + 3) And &HFFFF&))
        sHashA = Video_FrameFingerprint()
        If lCapFrames > 0 Then
            gTraceCapTarget = 2
            gTraceCapCount = 0
            gTraceCapOn = True
        End If
        For lFrame = lFirstFrames + 1 To lFrames
            If Not Emu_RunFrame() Then lOk = False: Exit For
            ApplyInputForFrame lFrame
            If lCapFrames > 0 And lFrame = lFirstFrames + lCapFrames Then gTraceCapOn = False
        Next lFrame
        gTraceCapOn = False
        lCapB = gTraceCapCount
        sHashB = Video_FrameFingerprint()
        If Not Lnx_StateLoad(sStatePath, sErr) Then
            lOk = False
            gLastError = "state load: " & sErr
        Else
            Audio_Clear
            lPcAfterLoad = Cpu_PC
            dCycAfterLoad = gSystemCycleCount
            dNextAfterLoad = gNextTimerEvent
            dCycAfterLoad2 = gSystemCycleCount
            bIrqAfterLoad = gSystemIRQ
            lxAfter = Cpu_X
            laAfter = Cpu_A
            lyAfter = Cpu_Y
            lspAfter = Cpu_SP
            sRamAfter = Hex8(gRam(Cpu_PC)) & Hex8(gRam((Cpu_PC + 1) And &HFFFF&)) & Hex8(gRam((Cpu_PC + 2) And &HFFFF&)) & Hex8(gRam((Cpu_PC + 3) And &HFFFF&))
            If lCapFrames > 0 Then
                gTraceCapTarget = 1
                gTraceCapCount = 0
                gTraceCapOn = True
            End If
            For lFrame = lFirstFrames + 1 To lFrames
                If Not Emu_RunFrame() Then lOk = False: Exit For
                ApplyInputForFrame lFrame
                If lCapFrames > 0 And lFrame = lFirstFrames + lCapFrames Then gTraceCapOn = False
            Next lFrame
            gTraceCapOn = False
            lCapA = gTraceCapCount
            sHashC = Video_FrameFingerprint()
        End If
        If lCapFrames > 0 Then
            lDiff = 0
            Do While lDiff < lCapA And lDiff < lCapB
                If gTraceCapBufA(lDiff) <> gTraceCapBufB(lDiff) Then Exit Do
                lDiff = lDiff + 1
            Loop
            sTraceDiff = "CAP_A=" & CStr(lCapA) & " CAP_B=" & CStr(lCapB) & " FIRSTDIFF=" & CStr(lDiff)
            If lDiff < lCapA Then sTraceDiff = sTraceDiff & " A=" & Hex16(gTraceCapBufA(lDiff))
            If lDiff < lCapB Then sTraceDiff = sTraceDiff & " B=" & Hex16(gTraceCapBufB(lDiff))
            sTraceDiff = sTraceDiff & " HEAD_A="
            For lDiff = 0 To 7
                sTraceDiff = sTraceDiff & Hex16(gTraceCapBufA(lDiff)) & " "
            Next lDiff
            sTraceDiff = sTraceDiff & " HEAD_B="
            For lDiff = 0 To 7
                sTraceDiff = sTraceDiff & Hex16(gTraceCapBufB(lDiff)) & " "
            Next lDiff
        End If
    Else
        For lFrame = 1 To lFrames
            If Not Emu_RunFrame() Then
                lOk = False
                Exit For
            End If
            ApplyInputForFrame lFrame
        Next lFrame
    End If
    lElapsed = timeGetTime() - t0
    sReport = "STATUS=" & IIfS(lOk, "OK", "HALTED") & vbCrLf
    sReport = sReport & "CART=" & gCartTitle & vbCrLf
    sReport = sReport & "CART_CRC=" & Hex32(gCartCrc) & vbCrLf
    sReport = sReport & "MFR=" & gCartManufacturer & vbCrLf
    sReport = sReport & "ROTATION=" & CStr(gCartRotation) & vbCrLf
    sReport = sReport & "BIOS_CRC=" & Hex32(Bus_BiosCrc()) & vbCrLf
    sReport = sReport & "FRAMES=" & CStr(gFrameCount) & vbCrLf
    sReport = sReport & "PC=" & Hex16(Cpu_PC) & vbCrLf
    sReport = sReport & "CYCLES=" & Format$(gSystemCycleCount, "0") & vbCrLf
    sReport = sReport & "W=" & CStr(gFrameW) & vbCrLf
    sReport = sReport & "H=" & CStr(gFrameH) & vbCrLf
    sReport = sReport & "HASH=" & Video_FrameFingerprint() & vbCrLf
    sReport = sReport & "NONBLACK=" & CStr(Video_NonBlackPixels()) & vbCrLf
    sReport = sReport & "HALT=" & CStr(gSystemHalt) & vbCrLf
    sReport = sReport & "INPUT=" & Hex16(Suzy_GetButtonData()) & vbCrLf
    sReport = sReport & "DISPADDR=" & Hex16(Mikie_DisplayAddress()) & " DMA=" & CStr(Mikie_DisplayDmaEnabled()) & " FLIP=" & CStr(Mikie_DisplayFlip()) & vbCrLf
    sReport = sReport & "PAL="
    Dim lpi As Long
    For lpi = 0 To 15
        sReport = sReport & Hex8(Mikie_PaletteRed(lpi)) & Hex8(Mikie_PaletteGreen(lpi)) & Hex8(Mikie_PaletteBlue(lpi)) & " "
    Next lpi
    sReport = sReport & vbCrLf
    sReport = sReport & "VRAM="
    Dim lva As Long
    lva = Mikie_DisplayAddress() And &HFFFF&
    For lpi = 0 To 15
        sReport = sReport & Hex8(gRam((lva + lpi) And &HFFFF&))
    Next lpi
    sReport = sReport & vbCrLf
    sReport = sReport & "MS=" & CStr(lElapsed) & vbCrLf
    If lElapsed > 0 Then
        sReport = sReport & "FPS=" & Format$(CDbl(gFrameCount) * 1000# / CDbl(lElapsed), "0.0") & vbCrLf
    End If
    sReport = sReport & "PROF_MIKIE_MS=" & Format$(gProfMikie * 1000#, "0") & " PROF_CPU_MS=" & Format$(gProfCpu * 1000#, "0") & " PROF_SUZY_MS=" & Format$(gProfSuzy * 1000#, "0") & " PROF_VIDEO_MS=" & Format$(gProfVideo * 1000#, "0") & " PROF_AUDIO_MS=" & Format$(gProfAudio * 1000#, "0") & vbCrLf
    sReport = sReport & "DBG_MIKIE_CALLS=" & CStr(gDbgMikieCalls) & " DBG_SOUND_CALLS=" & CStr(gDbgSoundCalls) & " DBG_SAMPLES=" & CStr(gDbgSamples) & " JOY_READS=" & CStr(gDbgJoyReads) & " JOY_NZ=" & CStr(gDbgJoyNonZero) & " JOY_LAST=" & Hex8(gDbgJoyLast) & vbCrLf
    sReport = sReport & "AUDIO_RATE=" & CStr(LNX_AUDIO_RATE) & vbCrLf
    sReport = sReport & "AUDIO_SAMPLES=" & CStr(Audio_TotalPushed()) & vbCrLf
    sReport = sReport & "AUDIO_DROPPED=" & CStr(Audio_TotalDropped()) & vbCrLf
    If Len(sPpm) > 0 Then
        If Video_SavePpm(sPpm) Then sReport = sReport & "PPM=OK" & vbCrLf Else sReport = sReport & "PPM=FAIL" & vbCrLf
    End If
    If Len(sBmp) > 0 Then
        If Video_SaveBmp(sBmp) Then sReport = sReport & "BMP=OK" & vbCrLf Else sReport = sReport & "BMP=FAIL" & vbCrLf
    End If
    If Len(sWav) > 0 Then
        lAudioFrames = Audio_WriteWav(sWav, 0)
        sReport = sReport & "WAV_FRAMES=" & CStr(lAudioFrames) & vbCrLf
    End If
    If Len(ArgGet("memdump", "")) > 0 Then
        If WriteWholeFile(ArgGet("memdump", ""), gRam, 65536) Then sReport = sReport & "MEMDUMP=OK" & vbCrLf
    End If
    If Eeprom_Dirty() Then
        If Eeprom_Save() Then sReport = sReport & "EEPROM_SAVED=OK" & vbCrLf
    End If
    sReport = sReport & "EEPROM_DETECTED=" & CStr(gCartEepromType) & vbCrLf
    If bStateTest Then
        If sHashB = sHashC And sHashB <> "" And lOk Then
            sReport = sReport & "STATETEST=PASS" & vbCrLf
        Else
            sReport = sReport & "STATETEST=FAIL" & vbCrLf
        End If
        sReport = sReport & "STATE_HASH=" & sHashA & "," & sHashB & "," & sHashC & vbCrLf
        sReport = sReport & "STATE_AFTER_LOAD_PC=" & Hex16(lPcAfterLoad) & " CYCLES=" & Format$(dCycAfterLoad, "0") & vbCrLf
        sReport = sReport & "STATE_CPU saved=" & CStr(laSaved) & "," & CStr(lxSaved) & "," & CStr(lySaved) & "," & CStr(lspSaved) & " loaded=" & CStr(laAfter) & "," & CStr(lxAfter) & "," & CStr(lyAfter) & "," & CStr(lspAfter) & vbCrLf
        sReport = sReport & "STATE_RAMCODE before=" & sRamBefore & " after=" & sRamAfter & vbCrLf
        sReport = sReport & "STATE_TIMING saved_next=" & Format$(dNextSaved, "0.000") & " loaded_next=" & Format$(dNextAfterLoad, "0.000") & " saved_cyc=" & Format$(dCycSaved, "0") & " loaded_cyc=" & Format$(dCycAfterLoad2, "0") & " saved_irq=" & CStr(dIrqSaved) & " loaded_irq=" & CStr(bIrqAfterLoad) & vbCrLf
        If lCapFrames > 0 Then sReport = sReport & "TRACEDIFF=" & sTraceDiff & vbCrLf
    End If
    If Len(gLastError) > 0 Then sReport = sReport & "ERROR=" & gLastError & vbCrLf
    If gDebugTrace Then
        sReport = sReport & "TRACE="
        For lFrame = 0 To 255
            sReport = sReport & Hex16(gTraceRing((gTraceIdx - 256 + lFrame) And 255)) & " "
        Next lFrame
        sReport = sReport & vbCrLf
    End If
    WriteReport sOut, sReport
    Exit Sub
Fatal:
    WriteReport sOut, "STATUS=FATAL" & vbCrLf & "ERROR=" & CStr(Err.Number) & " " & Err.Description & vbCrLf & "STAGE=" & gLastError & vbCrLf
End Sub

'================================================
' IIfS
'================================================
Private Function IIfS(ByVal cond As Boolean, ByVal a As String, ByVal b As String) As String
    If cond Then IIfS = a Else IIfS = b
End Function

'================================================
' RunUiTest
'================================================
Private Sub RunUiTest(ByVal sOut As String)
    Dim sBase   As String
    Dim lPages  As Long
    Dim i       As Long
    Dim sReport As String
    Dim sSnap   As String
    Dim lOk     As Boolean
    sBase = ArgGet("ppm", "tests\ui")
    If LCase$(Right$(sBase, 4)) = ".ppm" Then sBase = Left$(sBase, Len(sBase) - 4)
    gUseAudio = False
    gGamepadEnabled = False
    gMuted = False
    gMasterVolume = 85
    gUiSlot = 1
    gUiHudEnabled = True
    gUiHudMode = UI_HUD_MODE_COMPACT
    gUiHudCorner = UI_HUD_TL
    gUiNotifyEnabled = True
    gUiPointerMode = UI_POINTER_IDLE
    gLetterboxR = 0: gLetterboxG = 0: gLetterboxB = 0
    gAutoResume = True
    gRotationMode = -1
    gCartLoaded = False
    gCartTitle = ""
    gCartManufacturer = ""
    InputResetBindings
    InputResetAll
    UiPresent_Init
    LnxUiHost_Init
    LnxUiHost_Refresh
    LnxUiHost_OpenMenu
    lPages = gUiPageCount
    lOk = True
    For i = 0 To lPages - 1
        Ui_GotoPage i
        Ui_Render
        sSnap = sBase & "_" & CStr(i) & ".ppm"
        If Not UiSnapPpm(sSnap) Then lOk = False
    Next i
    gUiSlot = 3
    gUiHudMode = UI_HUD_MODE_DETAILED
    gUiHudCorner = UI_HUD_BR
    gLetterboxR = 10: gLetterboxG = 20: gLetterboxB = 30
    gRotationMode = 2
    gMasterVolume = 50
    gUiNotifyEnabled = True
    LnxUiHost_Refresh
    LnxUiHost_UpdateHud 59.9, False
    Ui_GotoPage 0
    Ui_Render
    sReport = "STATUS=" & IIfS(lOk, "PASS", "FAIL") & vbCrLf
    sReport = sReport & "UI_PAGES=" & CStr(lPages) & vbCrLf
    sReport = sReport & "UI_TITLE=" & gUiPageTitle(0) & vbCrLf
    sReport = sReport & "UI_BINDINGS=" & InputBindingsGetString() & vbCrLf
    sReport = sReport & "UI_SNAPS=" & sBase & "_0.ppm .. " & sBase & "_" & CStr(lPages - 1) & ".ppm" & vbCrLf
    WriteReport sOut, sReport
End Sub

'================================================
' RunCycleTest
' Verifies large cycle timestamps are rebased below overflow limits.
'================================================
Private Sub RunCycleTest(ByVal sOut As String)
    Dim dExpected As Double
    On Error GoTo Fail
    Mikie_Reset
    gSystemCycleCount = 2726162787#
    gLastRunCycleCount = gSystemCycleCount - 10#
    gNextTimerEvent = gSystemCycleCount + 27#
    gCPUWakeupTime = gSystemCycleCount + 123#
    gIRQEntryCycle = gSystemCycleCount - 55#
    Emu_RebaseCycleTimes
    dExpected = 578679139#
    If gSystemCycleCount <> dExpected Then GoTo Fail
    If gLastRunCycleCount <> dExpected - 10# Then GoTo Fail
    If gNextTimerEvent <> dExpected + 27# Then GoTo Fail
    If gCPUWakeupTime <> dExpected + 123# Then GoTo Fail
    If gIRQEntryCycle <> dExpected - 55# Then GoTo Fail
    Mikie_Poke 1, &H08
    If gNextTimerEvent <> gSystemCycleCount Then GoTo Fail
    gCPUWakeupTime = 0#
    gNextTimerEvent = 1E+30
    gSystemCycleCount = 1073741824#
    Emu_RebaseCycleTimes
    If gSystemCycleCount <> 0# Then GoTo Fail
    If gCPUWakeupTime <> 0# Then GoTo Fail
    If gNextTimerEvent <> 1E+30 Then GoTo Fail
    If RebaseTime(100#, 40#) <> 60# Then GoTo Fail
    If RebaseTime(0#, 40#) <> 0# Then GoTo Fail
    If RebaseTime(-1E+30, 40#) <> -1E+30 Then GoTo Fail
    WriteReport sOut, "STATUS=PASS" & vbCrLf & "CYCLE_REBASE_OK=True" & vbCrLf
    Exit Sub
Fail:
    WriteReport sOut, "STATUS=FAIL" & vbCrLf & "CYCLE_REBASE_OK=False" & vbCrLf & "ERROR=" & CStr(Err.Number) & " " & Err.Description & vbCrLf
End Sub

'================================================
' RunSoundTest
'================================================
Private Sub RunSoundTest(ByVal sOut As String)
    Dim i        As Long
    Dim bInit    As Boolean
    Dim bFlagsOk As Boolean
    Dim bFadeOk  As Boolean
    Dim bClipOk  As Boolean
    Dim bTotOk   As Boolean
    Dim lBlocks  As Long
    Dim sStatus  As String
    Dim sDevice  As String
    gUseAudio = True
    gAudioEnabled = False
    gLnxAudioOK = False
    gLnxAudioLastError = 0
    gLnxAudioBlocks = 0
    Audio_Reset
    bFadeOk = RunAudioRingSelfTest()
    Audio_Reset
    bClipOk = RunAudioClipSelfTest()
    Audio_Reset
    bTotOk = RunAudioCounterSelfTest()
    Audio_Reset
    bInit = LnxSound_Init()
    If bInit Then
        sDevice = "OPEN"
        bFlagsOk = (gLnxAudioOK And gAudioEnabled)
        For i = 1 To LNX_AUDIO_BUF_FRAMES * 12
            Audio_PushSample 1200, -1200
        Next i
        LnxSound_Service
        lBlocks = gLnxAudioBlocks
        LnxSound_Shutdown
        bFlagsOk = bFlagsOk And (Not gLnxAudioOK) And (Not gAudioEnabled)
        If bFlagsOk And lBlocks > 0 Then
            sStatus = "PASS"
        Else
            sStatus = "FAIL"
        End If
    Else
        sDevice = "UNAVAILABLE"
        lBlocks = 0
        bFlagsOk = (Not gLnxAudioOK) And (Not gAudioEnabled) And (gLnxAudioLastError <> 0)
        If bFlagsOk Then
            sStatus = "SKIP"
        Else
            sStatus = "FAIL"
        End If
    End If
    Audio_Reset
    WriteReport sOut, "STATUS=" & sStatus & vbCrLf & "SOUND_DEVICE=" & sDevice & vbCrLf & "SOUND_BLOCKS=" & CStr(lBlocks) & vbCrLf & "SOUND_ERROR=" & CStr(gLnxAudioLastError) & vbCrLf & "SOUND_ERROR_TEXT=" & LnxSound_ErrorText() & vbCrLf & "SOUND_FLAGS_OK=" & CStr(bFlagsOk) & vbCrLf & "AUDIO_RING_FADE_OK=" & CStr(bFadeOk) & vbCrLf & "AUDIO_FADE_CLIP_OK=" & CStr(bClipOk) & vbCrLf & "AUDIO_COUNTER_CLIP_OK=" & CStr(bTotOk) & vbCrLf
End Sub

'================================================
' RunAudioRingSelfTest
'================================================
Private Function RunAudioRingSelfTest() As Boolean
    Dim i       As Long
    Dim l       As Long
    Dim r       As Long
    Dim dropped As Long
    Dim firstL  As Long
    Dim firstR  As Long
    Dim tailL   As Long
    Dim tailR   As Long
    On Error GoTo Fail
    Audio_Reset
    Audio_FillSamples 12000, -12000, 100
    For i = 1 To 20
        If Not Audio_ReadSample(l, r) Then GoTo Fail
    Next i
    Audio_FillSamples -12000, 12000, 200
    dropped = Audio_DropOldest(100)
    If dropped <> 100 Then GoTo Fail
    If Audio_Available() <> 180 Then GoTo Fail
    If Not Audio_ReadSample(firstL, firstR) Then GoTo Fail
    If firstL < 9000 Or firstR > -9000 Then GoTo Fail
    For i = 1 To 127
        If Not Audio_ReadSample(l, r) Then GoTo Fail
    Next i
    If Not Audio_ReadSample(tailL, tailR) Then GoTo Fail
    If tailL <> -12000 Or tailR <> 12000 Then GoTo Fail
    Audio_Reset
    Audio_FillSamples 16000, -16000, 200
    Audio_FadeInHead
    If Not Audio_ReadSample(firstL, firstR) Then GoTo Fail
    If firstL < 0 Or firstL > 1000 Or firstR > 0 Or firstR < -1000 Then GoTo Fail
    RunAudioRingSelfTest = True
    Audio_Reset
    Exit Function
Fail:
    Audio_Reset
    RunAudioRingSelfTest = False
End Function

'================================================
' RunAudioClipSelfTest
' Exercises full-scale ring fades to confirm overflow-safe clamping.
'================================================
Private Function RunAudioClipSelfTest() As Boolean
    Dim i       As Long
    Dim l       As Long
    Dim r       As Long
    Dim dropped As Long
    Dim firstL  As Long
    Dim firstR  As Long
    On Error GoTo Fail
    Audio_Reset
    Audio_PushSample 32767, 32767
    For i = 1 To 87
        Audio_PushSample -32768, -32768
    Next i
    Audio_FadeInHead
    If Audio_Available() <> 88 Then GoTo Fail
    If Not Audio_ReadSample(firstL, firstR) Then GoTo Fail
    If firstL <> 373 Or firstR <> 373 Then GoTo Fail
    If Not Audio_ReadSample(l, r) Then GoTo Fail
    If l <> -32768 Or r <> -32768 Then GoTo Fail
    Audio_Reset
    Audio_PushSample 32767, 32767
    Audio_PushSample 0, 0
    Audio_PushSample -32768, -32768
    For i = 1 To 87
        Audio_PushSample 32767, 32767
    Next i
    If Not Audio_ReadSample(l, r) Then GoTo Fail
    dropped = Audio_DropOldest(1)
    If dropped <> 1 Then GoTo Fail
    If Audio_Available() <> 88 Then GoTo Fail
    If Not Audio_ReadSample(firstL, firstR) Then GoTo Fail
    If firstL <> 32022 Or firstR <> 32022 Then GoTo Fail
    If Not Audio_ReadSample(l, r) Then GoTo Fail
    If l <> 32767 Or r <> 32767 Then GoTo Fail
    RunAudioClipSelfTest = True
    Audio_Reset
    Exit Function
Fail:
    Audio_Reset
    RunAudioClipSelfTest = False
End Function

'================================================
' RunAudioCounterSelfTest
' Verifies audio counters and the saturating helper do not overflow.
'================================================
Private Function RunAudioCounterSelfTest() As Boolean
    On Error GoTo Fail
    Audio_Reset
    Audio_TestSetTotals 2147483646, 2147483646
    Audio_PushSample 0, 0
    If Audio_TotalPushed() <> 2147483647 Then GoTo Fail
    If Audio_TotalDropped() <> 2147483646 Then GoTo Fail
    Audio_FillSamples 0, 0, 1048576
    If Audio_TotalPushed() <> 2147483647 Then GoTo Fail
    If Audio_TotalDropped() <> 2147483647 Then GoTo Fail
    If Audio_Available() <> 1048576 Then GoTo Fail
    Audio_PushSample 0, 0
    If Audio_TotalPushed() <> 2147483647 Then GoTo Fail
    If Audio_TotalDropped() <> 2147483647 Then GoTo Fail
    Audio_Reset
    Audio_FillSamples 0, 0, 1048576
    Audio_TestSetTotals 2147483647, 2147483645
    Audio_FillSamples 0, 0, 5
    If Audio_TotalPushed() <> 2147483647 Then GoTo Fail
    If Audio_TotalDropped() <> 2147483647 Then GoTo Fail
    If SatAddLong(10, 5) <> 15 Then GoTo Fail
    If SatAddLong(2147483646, 1) <> 2147483647 Then GoTo Fail
    If SatAddLong(2147483647, 1) <> 2147483647 Then GoTo Fail
    RunAudioCounterSelfTest = True
    Audio_Reset
    Exit Function
Fail:
    Audio_Reset
    RunAudioCounterSelfTest = False
End Function

'================================================
' RunAudioTest
'================================================
Private Sub RunAudioTest(ByVal sOut As String)
    Dim sCart     As String
    Dim sBios     As String
    Dim sErr      As String
    Dim bGateOk   As Boolean
    Dim bClearOk  As Boolean
    Dim i         As Long
    Dim dC1       As Double
    Dim dC2       As Double
    Dim dC3       As Double
    Dim lPushed1  As Long
    Dim lPushed2  As Long
    Dim lPushed3  As Long
    Dim dExpected As Double
    Dim dErr1     As Double
    Dim dErr3     As Double
    sCart = ArgGet("cart", "")
    sBios = ArgGet("bios", "")
    gTestMode = False
    gUseAudio = True
    gMuted = False
    gLnxAudioOK = False
    gAudioEnabled = False
    LnxSound_SyncState
    bGateOk = (Not gAudioEnabled)
    gLnxAudioOK = True
    LnxSound_SyncState
    bGateOk = bGateOk And gAudioEnabled
    Audio_PushSample 1000, -1000
    gMuted = True
    LnxSound_SyncState
    bClearOk = (Not gAudioEnabled) And (Audio_Available() = 0)
    gMuted = False
    LnxSound_SyncState
    bClearOk = bClearOk And gAudioEnabled
    gLnxAudioOK = False
    gAudioEnabled = False
    Audio_Reset
    Bus_InitMemory
    Mikie_Reset
    Suzy_Reset
    Cpu_Init
    If Not Bios_LoadSelected(sBios, "", sErr) Then
        WriteReport sOut, "STATUS=LOAD_ERROR" & vbCrLf & "ERROR=" & sErr & vbCrLf
        Exit Sub
    End If
    If Not Emu_LoadCart(sCart, sErr) Then
        WriteReport sOut, "STATUS=LOAD_ERROR" & vbCrLf & "ERROR=" & sErr & vbCrLf
        Exit Sub
    End If
    gAudioEnabled = True
    Mikie_AudioCaptureReset
    Audio_Clear
    i = gFrameCount
    dC1 = gSystemCycleCount
    Do While gFrameCount < i + 150
        If Not Emu_RunFrame() Then Exit Do
    Loop
    dC1 = gSystemCycleCount - dC1
    lPushed1 = Audio_TotalPushed()
    gLnxAudioOK = True
    gMuted = True
    LnxSound_SyncState
    i = gFrameCount
    dC2 = gSystemCycleCount
    Do While gFrameCount < i + 150
        If Not Emu_RunFrame() Then Exit Do
    Loop
    dC2 = gSystemCycleCount - dC2
    lPushed2 = Audio_TotalPushed()
    gMuted = False
    LnxSound_SyncState
    i = gFrameCount
    dC3 = gSystemCycleCount
    Do While gFrameCount < i + 150
        If Not Emu_RunFrame() Then Exit Do
    Loop
    dC3 = gSystemCycleCount - dC3
    lPushed3 = Audio_TotalPushed()
    gLnxAudioOK = False
    LnxSound_SyncState
    dExpected = dC1 * CDbl(LNX_AUDIO_RATE) / CDbl(HANDY_SYSTEM_FREQ)
    dErr1 = Abs(CDbl(lPushed1) - dExpected)
    dExpected = dC3 * CDbl(LNX_AUDIO_RATE) / CDbl(HANDY_SYSTEM_FREQ)
    dErr3 = Abs(CDbl(lPushed3 - lPushed2) - dExpected)
    WriteReport sOut, "STATUS=PASS" & vbCrLf & _
        "AUDIO_GATE_OK=" & CStr(bGateOk) & vbCrLf & _
        "AUDIO_CLEAR_OK=" & CStr(bClearOk) & vbCrLf & _
        "AUDIO_PHASE1_SAMPLES=" & CStr(lPushed1) & vbCrLf & _
        "AUDIO_PHASE1_ERR=" & Format$(dErr1, "0.000") & vbCrLf & _
        "AUDIO_MUTE_SILENT=" & CStr(lPushed2 = lPushed1) & vbCrLf & _
        "AUDIO_PHASE3_SAMPLES=" & CStr(lPushed3 - lPushed2) & vbCrLf & _
        "AUDIO_PHASE3_ERR=" & Format$(dErr3, "0.000") & vbCrLf & _
        "AUDIO_PHASE_CYCLES=" & Format$(dC1, "0") & "," & Format$(dC2, "0") & "," & Format$(dC3, "0") & vbCrLf & _
        "AUDIO_RATE=" & CStr(LNX_AUDIO_RATE) & vbCrLf & _
        "FRAMES=" & CStr(gFrameCount) & vbCrLf & _
        "CYCLES=" & Format$(gSystemCycleCount, "0") & vbCrLf & _
        "HASH=" & Video_FrameFingerprint() & vbCrLf
End Sub

'================================================
' InputCheck
'================================================
Private Sub InputCheck(ByVal sName As String, ByVal bOk As Boolean, ByRef sFailed As String)
    If Not bOk Then
        mInputFails = mInputFails + 1
        If Len(sFailed) > 0 Then sFailed = sFailed & ","
        sFailed = sFailed & sName
    End If
End Sub

'================================================
' InputPressCheck
'================================================
Private Sub InputPressCheck(ByVal sName As String, ByVal lKey As Long, ByVal lBit As Long, ByRef sFailed As String)
    Dim lMask As Long
    InputSetKey lKey, True
    lMask = InputButtonMask()
    InputCheck sName & "-press", ((lMask And lBit) = lBit), sFailed
    InputSetKey lKey, False
    lMask = InputButtonMask()
    InputCheck sName & "-release", ((lMask And lBit) = 0), sFailed
End Sub

'================================================
' RunInputTest
'================================================
Private Sub RunInputTest(ByVal sOut As String)
    Dim lMask   As Long
    Dim sFailed As String
    mInputFails = 0
    sFailed = ""
    gGamepadEnabled = False
    gRotationMode = 0
    InputResetBindings
    InputResetAll
    InputCheck "idle", (InputButtonMask() = 0), sFailed
    InputPressCheck "X=A", vbKeyX, &H1&, sFailed
    InputPressCheck "C=B", vbKeyC, &H2&, sFailed
    InputPressCheck "1=Option1", vbKey1, &H8&, sFailed
    InputPressCheck "2=Option2", vbKey2, &H4&, sFailed
    InputPressCheck "Return=Pause", vbKeyReturn, &H100&, sFailed
    InputPressCheck "Left", vbKeyLeft, &H10&, sFailed
    InputPressCheck "Right", vbKeyRight, &H20&, sFailed
    InputPressCheck "Up", vbKeyUp, &H40&, sFailed
    InputPressCheck "Down", vbKeyDown, &H80&, sFailed
    InputSetKey vbKeyX, True
    InputSetKey vbKeyC, True
    InputSetKey vbKeyRight, True
    lMask = InputButtonMask()
    InputCheck "multi-key", ((lMask And &H23&) = &H23&), sFailed
    InputResetAll
    InputCheck "reset-all", (InputButtonMask() = 0), sFailed
    gRotationMode = 1
    InputSetKey vbKeyUp, True
    lMask = InputButtonMask()
    InputCheck "rot1-up", ((lMask And &H20&) = &H20&), sFailed
    InputSetKey vbKeyUp, False
    gRotationMode = 2
    InputSetKey vbKeyUp, True
    lMask = InputButtonMask()
    InputCheck "rot2-up", ((lMask And &H10&) = &H10&), sFailed
    InputSetKey vbKeyUp, False
    gRotationMode = 0
    InputBindAction LNX_BIND_A, vbKeyG
    InputSetKey vbKeyG, True
    lMask = InputButtonMask()
    InputCheck "rebind-new", ((lMask And &H1&) = &H1&), sFailed
    InputSetKey vbKeyG, False
    InputSetKey vbKeyX, True
    lMask = InputButtonMask()
    InputCheck "rebind-old", ((lMask And &H1&) = 0), sFailed
    InputSetKey vbKeyX, False
    InputResetBindings
    WriteReport sOut, "STATUS=" & IIfS2(mInputFails = 0, "PASS", "FAIL") & vbCrLf & "INPUTTEST_FAILS=" & CStr(mInputFails) & vbCrLf & "INPUTTEST_FAILED=" & sFailed & vbCrLf & "INPUTTEST_BINDINGS=" & InputBindingsGetString() & vbCrLf
End Sub

'================================================
' EeClock
'================================================
Private Sub EeClock(ByVal bitVal As Boolean)
    Dim cnt   As Long
    Dim iodat As Long
    If bitVal Then iodat = &H10& Else iodat = 0
    Eeprom_ProcessIO &H10&, iodat
    cnt = mEeCs
    Eeprom_ProcessCounter cnt
    cnt = mEeCs Or 2
    Eeprom_ProcessCounter cnt
End Sub

'================================================
' EeSendBits
'================================================
Private Sub EeSendBits(ByVal value As Long, ByVal nBits As Long)
    Dim i As Long
    For i = nBits - 1 To 0 Step -1
        EeClock ((value And Shl32(1, i)) <> 0)
    Next i
End Sub

'================================================
' EeChipSelect
'================================================
Private Sub EeChipSelect(ByVal active As Boolean)
    If active Then
        mEeCs = &H80&
        Eeprom_ProcessIO &H10&, 0
        Eeprom_ProcessCounter mEeCs
    Else
        mEeCs = 0
        Eeprom_ProcessIO &H10&, 0
        Eeprom_ProcessCounter 0
        Eeprom_ProcessCounter 2
        Eeprom_ProcessCounter 0
    End If
End Sub

'================================================
' EeReadByte
'================================================
Private Function EeReadByte(ByVal addr As Long) As Long
    Dim i As Long
    Dim v As Long
    EeChipSelect True
    EeClock True
    EeSendBits (&H100& Or addr), 9
    v = 0
    For i = 0 To 7
        EeClock False
        v = v * 2
        If Eeprom_OutputBit() Then v = v Or 1
    Next i
    EeChipSelect False
    EeReadByte = v
End Function

'================================================
' RunEeTest
'================================================
Private Sub RunEeTest(ByVal sOut As String)
    Dim lRead     As Long
    Dim lExpected As Long
    Dim bOk       As Boolean
    Eeprom_SetType &H81&
    EeChipSelect True
    EeClock True
    EeSendBits &H60&, 9
    EeChipSelect False
    EeChipSelect True
    EeClock True
    EeSendBits (&H80& Or 5), 9
    EeSendBits &HA5&, 8
    EeChipSelect False
    lRead = EeReadByte(5)
    bOk = (lRead = &HA5&)
    EeChipSelect True
    EeClock True
    EeSendBits (&H80& Or &H22&), 9
    EeSendBits &H3C&, 8
    EeChipSelect False
    lExpected = EeReadByte(&H22&)
    If lExpected <> &H3C& Then bOk = False
    If EeReadByte(5) <> &HA5& Then bOk = False
    WriteReport sOut, "STATUS=" & IIfS2(bOk, "PASS", "FAIL") & vbCrLf & "EEPROM_READ=" & Hex8(lRead) & vbCrLf & "EEPROM_READ2=" & Hex8(lExpected) & vbCrLf
End Sub

'================================================
' IIfS2
'================================================
Private Function IIfS2(ByVal cond As Boolean, ByVal a As String, ByVal b As String) As String
    If cond Then IIfS2 = a Else IIfS2 = b
End Function

'================================================
' UiSnapPpm
'================================================
Private Function UiSnapPpm(ByVal sPath As String) As Boolean
    Dim f      As Long
    Dim x      As Long
    Dim y      As Long
    Dim i      As Long
    Dim c      As Long
    Dim aRow() As Byte
    On Error GoTo Fail
    f = FreeFile
    Open sPath For Binary Access Write As #f
    Put #f, , "P6" & vbLf & CStr(UI_W) & " " & CStr(UI_H) & vbLf & "255" & vbLf
    ReDim aRow(0 To UI_W * 3 - 1)
    i = 0
    For y = 0 To UI_H - 1
        For x = 0 To UI_W - 1
            c = gUiPix(i)
            aRow(x * 3) = CByte((c \ 65536) And &HFF&)
            aRow(x * 3 + 1) = CByte((c \ 256) And &HFF&)
            aRow(x * 3 + 2) = CByte(c And &HFF&)
            i = i + 1
        Next x
        Put #f, , aRow
    Next y
    Close #f
    UiSnapPpm = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    On Error GoTo 0
    UiSnapPpm = False
End Function

'================================================
' RunCpuTest
'================================================
Private Sub RunCpuTest(ByVal sOut As String)
    Dim aData()         As Byte
    Dim sPath           As String
    Dim sErr            As String
    Dim lStart          As Long
    Dim lPass           As Long
    Dim lMaxSteps       As Double
    Dim lSteps          As Double
    Dim lLastPc         As Long
    Dim lSame           As Long
    Dim i               As Long
    Dim sReport         As String
    Dim aTrace(0 To 31) As Long
    Dim lTraceN         As Long
    sPath = ArgGet("bin", "")
    If Len(sPath) = 0 Then sPath = "tests\assets\6502_functional_test.bin"
    lStart = ArgLong("start", &H400&)
    lPass = ArgLong("pass", &H3469&)
    lMaxSteps = CDbl(ArgLong("steps", 200000000))
    If Not ReadWholeFile(sPath, aData, sErr) Then
        WriteReport sOut, "STATUS=LOAD_ERROR" & vbCrLf & "ERROR=" & sErr & vbCrLf
        Exit Sub
    End If
    For i = 0 To 65535
        gRam(i) = &HFF&
    Next i
    For i = 0 To UBound(aData) - LBound(aData)
        If i <= 65535 Then gRam(i) = aData(LBound(aData) + i)
    Next i
    gTestMode = True
    gSystemCycleCount = 0#
    gNextTimerEvent = 1E+30
    Cpu_Init
    Cpu_PC = lStart
    Cpu_SP = &HFF&
    Cpu_I = 1
    gSystemIRQ = False
    gSystemCPUSleep = False
    gSystemHalt = False
    lSame = 0
    lLastPc = -1
    For lSteps = 1# To lMaxSteps
        If Cpu_PC = lPass Then Exit For
        If Cpu_PC = lLastPc Then
            lSame = lSame + 1
            If lSame > 8 Then Exit For
        Else
            lLastPc = Cpu_PC
            lSame = 0
        End If
        aTrace(lTraceN And 31) = Cpu_PC
        lTraceN = lTraceN + 1
        Cpu_Update
    Next lSteps
    sReport = ""
    If Cpu_PC = lPass Then
        sReport = "STATUS=PASS" & vbCrLf
    Else
        sReport = "STATUS=FAIL" & vbCrLf
    End If
    sReport = sReport & "PC=" & Hex16(Cpu_PC) & vbCrLf
    sReport = sReport & "STEPS=" & Format$(lSteps, "0") & vbCrLf
    sReport = sReport & "CYCLES=" & Format$(gSystemCycleCount, "0") & vbCrLf
    sReport = sReport & "A=" & Hex8(Cpu_A) & " X=" & Hex8(Cpu_X) & " Y=" & Hex8(Cpu_Y) & " SP=" & Hex8(Cpu_SP) & vbCrLf
    sReport = sReport & "PS=" & Hex8(Cpu_PS()) & vbCrLf
    If Cpu_PC <> lPass Then
        sReport = sReport & "TRACE="
        For i = 0 To 31
            sReport = sReport & Hex16(aTrace((lTraceN - 32 + i) And 31)) & " "
        Next i
        sReport = sReport & vbCrLf
    End If
    WriteReport sOut, sReport
End Sub

'================================================
' ApplyPressSchedule
'================================================
Private Sub ApplyPressSchedule()
    mPressCount = 0
End Sub

'================================================
' ApplyInputForFrame
'================================================
Private Sub ApplyInputForFrame(ByVal lFrame As Long)
    Dim i        As Long
    Dim s        As String
    Dim p()      As String
    Dim lFrameAt As Long
    Dim lMask    As Long
    Dim lHold    As Long
    Dim lMaskNow As Long
    For i = 0 To mArgCount - 1
        If mArgName(i) = "press" Then
            s = Replace$(mArgValue(i), ",", ":")
            p = Split(s, ":")
            If UBound(p) >= 1 Then
                lFrameAt = CLng(Val(p(0)))
                lMask = Val("&H" & p(1))
                lHold = 1000000
                If UBound(p) >= 2 Then lHold = CLng(Val(p(2)))
                If lFrame >= lFrameAt And lFrame < lFrameAt + lHold Then lMaskNow = lMaskNow Or lMask
            End If
        End If
    Next i
    Suzy_SetButtonData lMaskNow And &H1FF&
End Sub

'================================================
' ParseArgs
'================================================
Private Sub ParseArgs()
    Dim sCmd   As String
    Dim i      As Long
    Dim n      As Long
    Dim c      As String
    Dim sCur   As String
    Dim bQuote As Boolean
    Dim aTok() As String
    Dim lTok   As Long
    Dim sName  As String
    Dim sVal   As String
    mArgCount = 0
    ReDim mArgName(0 To 63)
    ReDim mArgValue(0 To 63)
    sCmd = Command$()
    n = Len(sCmd)
    bQuote = False
    sCur = ""
    lTok = 0
    ReDim aTok(0 To 63)
    For i = 1 To n
        c = Mid$(sCmd, i, 1)
        If c = """" Then
            bQuote = Not bQuote
        ElseIf c = " " And Not bQuote Then
            If Len(sCur) > 0 Then
                If lTok <= 63 Then aTok(lTok) = sCur
                lTok = lTok + 1
                sCur = ""
            End If
        Else
            sCur = sCur & c
        End If
    Next i
    If Len(sCur) > 0 Then
        If lTok <= 63 Then aTok(lTok) = sCur
        lTok = lTok + 1
    End If
    mArgCount = 0
    For i = 0 To lTok - 1
        If i <= 63 Then
            sName = aTok(i)
            If Left$(sName, 1) = "/" Or Left$(sName, 1) = "-" Then
                sName = Mid$(sName, 2)
                sVal = ""
                Dim p As Long
                p = InStr(sName, ":")
                If p > 0 Then
                    sVal = Mid$(sName, p + 1)
                    sName = Left$(sName, p - 1)
                End If
                mArgName(mArgCount) = LCase$(sName)
                mArgValue(mArgCount) = sVal
                mArgCount = mArgCount + 1
            End If
        End If
    Next i
End Sub

'================================================
' ArgGet
'================================================
Private Function ArgGet(ByVal sName As String, ByVal sDefault As String) As String
    Dim i As Long
    sName = LCase$(sName)
    For i = mArgCount - 1 To 0 Step -1
        If mArgName(i) = sName Then
            ArgGet = mArgValue(i)
            Exit Function
        End If
    Next i
    ArgGet = sDefault
End Function

'================================================
' ArgHas
'================================================
Private Function ArgHas(ByVal sName As String) As Boolean
    Dim i As Long
    sName = LCase$(sName)
    For i = 0 To mArgCount - 1
        If mArgName(i) = sName Then
            ArgHas = True
            Exit Function
        End If
    Next i
    ArgHas = False
End Function

'================================================
' ArgLong
'================================================
Private Function ArgLong(ByVal sName As String, ByVal lDefault As Long) As Long
    Dim s As String
    Dim v As Double
    s = ArgGet(sName, "")
    If Len(s) = 0 Then
        ArgLong = lDefault
    Else
        v = Val(s)
        If v > 2147483647# Then v = 2147483647#
        If v < -2147483648# Then v = -2147483648#
        ArgLong = CLng(v)
    End If
End Function

'================================================
' ArgPos
'================================================
Private Function ArgPos(ByVal lIndex As Long) As String
    Dim sCmd   As String
    Dim i      As Long
    Dim n      As Long
    Dim c      As String
    Dim sCur   As String
    Dim bQuote As Boolean
    Dim lPos   As Long
    sCmd = Command$()
    n = Len(sCmd)
    bQuote = False
    sCur = ""
    lPos = 0
    For i = 1 To n + 1
        If i <= n Then c = Mid$(sCmd, i, 1) Else c = " "
        If c = """" Then
            bQuote = Not bQuote
        ElseIf c = " " And Not bQuote Then
            If Len(sCur) > 0 Then
                If Left$(sCur, 1) <> "/" And Left$(sCur, 1) <> "-" Then
                    If lPos = lIndex Then
                        ArgPos = sCur
                        Exit Function
                    End If
                    lPos = lPos + 1
                End If
                sCur = ""
            End If
        Else
            sCur = sCur & c
        End If
    Next i
    ArgPos = ""
End Function

'================================================
' WriteReport
'================================================
Private Sub WriteReport(ByVal sOut As String, ByVal sText As String)
    Dim sPath As String
    If Len(sOut) = 0 Then sPath = "LNXEmuVB6_headless.log" Else sPath = sOut
    WriteTextFile sPath, sText
End Sub
