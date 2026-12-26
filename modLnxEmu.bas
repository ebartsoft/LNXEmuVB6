Attribute VB_Name = "modLnxEmu"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxEmu
' Purpose: Machine lifecycle, cartridge loading (file or ZIP) and frame step.
' ============================================================================

Private Const CYCLE_REBASE_STEP As Double = 1073741824#

Public gLoadedRomPath  As String
Public gLoadedBiosPath As String

'================================================
' Emu_SystemReset
'================================================
Public Sub Emu_SystemReset()
    gSystemCycleCount = 0#
    gLastRunCycleCount = 0#
    gNextTimerEvent = 0#
    gCPUWakeupTime = 0#
    gIRQEntryCycle = 0#
    gCPUBootAddress = 0
    gSystemIRQ = False
    gSystemNMI = False
    gSystemCPUSleep = False
    gSystemCPUSleep_Saved = False
    gSystemHalt = False
    gFrameCount = 0
    gScreenUpdateRequired = False
    gFrameReady = False
    gMemMapValue = 0
    Bus_ResetMemory
    Cart_Reset
    Eeprom_Reset
    Mikie_Reset
    Suzy_Reset
    Audio_Reset
    Cpu_Reset
    gFrameW = HANDY_SCREEN_WIDTH
    gFrameH = HANDY_SCREEN_HEIGHT
End Sub

'================================================
' Emu_PowerDownReset
' Invoked from Mikey when the program clears SYSCTL1 bit 1 (power-down).
'================================================
Public Sub Emu_PowerDownReset()
    Emu_SystemReset
    gSystemHalt = True
End Sub

'================================================
' Emu_Step
' One CPU instruction plus any pending Mikey update before it.
'================================================
Public Sub Emu_Step()
#If EMU_DEBUG Then
    Dim t0 As Double
    On Error GoTo StepFail
#End If
    If gSystemHalt Then Exit Sub
#If EMU_DEBUG Then
    If gTraceCapOn Then
        If gTraceCapCount < 500000 Then
            If gTraceCapTarget = 1 Then
                gTraceCapBufA(gTraceCapCount) = Cpu_PC
            Else
                gTraceCapBufB(gTraceCapCount) = Cpu_PC
            End If
            gTraceCapCount = gTraceCapCount + 1
        End If
    End If
    If gDebugTrace Then
        gTraceRing(gTraceIdx And 255) = Cpu_PC
        gTraceIdx = gTraceIdx + 1
    End If
#End If
    If gSystemCycleCount >= gNextTimerEvent Then
#If EMU_DEBUG Then
        t0 = ProfNow()
        gDbgMikieCalls = gDbgMikieCalls + 1
#End If
        Mikie_Update
#If EMU_DEBUG Then
        gProfMikie = gProfMikie + (ProfNow() - t0)
#End If
    End If
#If EMU_DEBUG Then
    t0 = ProfNow()
#End If
    Cpu_Update
#If EMU_DEBUG Then
    gProfCpu = gProfCpu + (ProfNow() - t0)
#End If
    If gSystemCPUSleep Then
        gSystemCycleCount = gNextTimerEvent
    End If
    Exit Sub
#If EMU_DEBUG Then
StepFail:
    gLastError = "Emu_Step error " & CStr(Err.Number) & " at PC=" & Hex16(Cpu_PC) & " op=" & Hex8(Cpu_Opcode) & " cyc=" & Format$(gSystemCycleCount, "0")
    gSystemHalt = True
#End If
End Sub

'================================================
' Emu_RunFrame
' Runs until the next VBlank frame boundary. Returns False on halt or guard expiry.
'================================================
Public Function Emu_RunFrame() As Boolean
#If EMU_DEBUG Then
    Dim lGuard As Long
    lGuard = 0
#End If
    gScreenUpdateRequired = False
#If EMU_DEBUG Then
    If gTraceCapOn Or gDebugTrace Then
        Do While Not gScreenUpdateRequired
            If gSystemHalt Then Exit Function
            Emu_Step
            lGuard = lGuard + 1
            If lGuard > 1500000 Then
                gLastError = "Frame guard expired"
                Exit Function
            End If
        Loop
    Else
        If Not Cpu_RunLoop(0#, False, 1500000) Then Exit Function
    End If
#Else
    If Not Cpu_RunLoop(0#, False, 1500000) Then Exit Function
#End If
    gFrameCount = SatAddLong(gFrameCount, 1)
    gScreenUpdateRequired = False
#If EMU_DEBUG Then
    Dim tAudio As Double
    tAudio = ProfNow()
#End If
    Mikie_AudioEndOfFrame
#If EMU_DEBUG Then
    gProfAudio = gProfAudio + (ProfNow() - tAudio)
#End If
    Emu_RebaseCycleTimes
    Emu_RunFrame = True
End Function

'================================================
' Emu_RunCycles
' Host-paced execution: advances the guest to an absolute 16 MHz cycle target
' without treating timer-2 underflows as video frames. Used by the GUI so a
' game that reprograms timer 2 as a short periodic tick cannot flood frame
' capture/rendering or stall emulated time. Audio is flushed once at the end.
'================================================
Public Function Emu_RunCycles(ByVal targetCycle As Double) As Boolean
#If EMU_DEBUG Then
    Dim lGuard As Long
    lGuard = 0
#End If
#If EMU_DEBUG Then
    If gTraceCapOn Or gDebugTrace Then
        Do While gSystemCycleCount < targetCycle
            If gSystemHalt Then Exit Function
            Emu_Step
            lGuard = lGuard + 1
            If lGuard > 2000000 Then
                gLastError = "Cycle guard expired"
                Exit Function
            End If
        Loop
    Else
        If Not Cpu_RunLoop(targetCycle, True, 2000000) Then Exit Function
    End If
#Else
    If Not Cpu_RunLoop(targetCycle, True, 2000000) Then Exit Function
#End If
    gFrameCount = SatAddLong(gFrameCount, 1)
#If EMU_DEBUG Then
    Dim tAudio As Double
    tAudio = ProfNow()
#End If
    Mikie_AudioEndOfFrame
#If EMU_DEBUG Then
    gProfAudio = gProfAudio + (ProfNow() - tAudio)
#End If
    Emu_RebaseCycleTimes
    Emu_RunCycles = True
End Function

'================================================
' Emu_RebaseCycleTimes
' Normalizes the master cycle timeline by subtracting a multiple of the rebase step.
'================================================
Public Sub Emu_RebaseCycleTimes()
    Dim offset As Double
    If gSystemCycleCount < CYCLE_REBASE_STEP Then Exit Sub
    offset = Int(gSystemCycleCount / CYCLE_REBASE_STEP) * CYCLE_REBASE_STEP
    gSystemCycleCount = gSystemCycleCount - offset
    gLastRunCycleCount = RebaseTime(gLastRunCycleCount, offset)
    gNextTimerEvent = RebaseTime(gNextTimerEvent, offset)
    gCPUWakeupTime = RebaseTime(gCPUWakeupTime, offset)
    gIRQEntryCycle = RebaseTime(gIRQEntryCycle, offset)
    Mikie_RebaseTimes offset
End Sub

'================================================
' Emu_LoadBios
'================================================
Public Function Emu_LoadBios(ByVal sPath As String) As Boolean
    Dim sErr As String
    If Bus_LoadBios(sPath, sErr) Then
        gLoadedBiosPath = sPath
        Emu_LoadBios = True
    Else
        gLastError = sErr
        Emu_LoadBios = False
    End If
End Function

'================================================
' Emu_LoadCart
' Loads a cartridge from a raw .lnx/.o/.bin file or a single-entry ZIP archive.
'================================================
Public Function Emu_LoadCart(ByVal sPath As String, ByRef sErr As String) As Boolean
    Dim aData()    As Byte
    Dim sName      As String
    Dim lSize      As Long
    Dim lI         As Long
    Dim lBest      As Long
    Dim sLower     As String
    Dim z          As CZipFile
    Dim lCount     As Long
    Dim lEntrySize As Currency
    On Error GoTo Fail
    sErr = ""
    gLoadedMediaHash = ""
    If Not FileExistsL(sPath) Then
        sErr = "Cartridge file not found: " & sPath
        Exit Function
    End If
    sName = FileBaseName(sPath)
    sLower = LCase$(sPath)
    If Right$(sLower, 4) = ".zip" Then
        Set z = New CZipFile
        If Not z.OpenFile(sPath) Then
            sErr = "Unable to open ZIP: " & z.LastError
            Exit Function
        End If
        lBest = -1
        lCount = z.count
        For lI = 0 To lCount - 1
            If Not z.EntryIsDirectory(lI) Then
                lEntrySize = z.EntrySize(lI)
                If lEntrySize > 0 And lEntrySize <= 4194304@ Then
                    If lBest < 0 Then lBest = lI
                    Select Case LCase$(Right$(z.EntryName(lI), 4))
                        Case ".lnx", ".bin", ".rom"
                            lBest = lI
                            Exit For
                    End Select
                End If
            End If
        Next lI
        If lBest < 0 Then
            z.CloseArchive
            sErr = "ZIP archive contains no loadable cartridge entry."
            Exit Function
        End If
        z.ExtractAt lBest, aData
        If UBound(aData) >= 0 Then sName = FileBaseName(z.EntryName(lBest))
        z.CloseArchive
        Set z = Nothing
        lSize = UBound(aData) - LBound(aData) + 1
    Else
        If Not ReadWholeFile(sPath, aData, sErr) Then Exit Function
        lSize = UBound(aData) - LBound(aData) + 1
    End If
#If RETROUI_SHELL Then
    gLoadedMediaHash = RetroHash_MD5Hex(aData)
#End If
    If Not Cart_Load(aData, lSize, sName, sErr) Then Exit Function
    Eeprom_SetType gCartEepromType
    Emu_SystemReset
    gCartTitle = Cart_DisplayTitle()
    gLoadedRomPath = sPath
    Emu_LoadCart = True
    Exit Function
Fail:
    gLoadedMediaHash = ""
    sErr = "Cartridge load failed: " & Err.Description
    On Error Resume Next
    If Not z Is Nothing Then z.CloseArchive
    Set z = Nothing
    On Error GoTo 0
    Emu_LoadCart = False
End Function

'================================================
' Cart_DisplayTitle
'================================================
Private Function Cart_DisplayTitle() As String
    If Len(gCartTitle) > 0 Then
        Cart_DisplayTitle = gCartTitle
    Else
        Cart_DisplayTitle = "Unknown cartridge"
    End If
End Function

'================================================
' FileBaseName
'================================================
Public Function FileBaseName(ByVal sPath As String) As String
    Dim p As Long
    Dim s As String
    s = sPath
    p = InStrRev(s, "\")
    If p > 0 Then s = Mid$(s, p + 1)
    p = InStrRev(s, "/")
    If p > 0 Then s = Mid$(s, p + 1)
    p = InStrRev(s, ".")
    If p > 1 Then s = Left$(s, p - 1)
    FileBaseName = s
End Function

'================================================
' FileDirName
'================================================
Public Function FileDirName(ByVal sPath As String) As String
    Dim p As Long
    p = InStrRev(sPath, "\")
    If p > 0 Then
        FileDirName = Left$(sPath, p - 1)
    Else
        FileDirName = ""
    End If
End Function
