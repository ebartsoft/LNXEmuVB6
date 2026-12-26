Attribute VB_Name = "modEmuAdapter"
Option Explicit
Option Base 0

' LNXEmuVB6 - RetroUI VB6 v2.0.0 shell adapter for the Atari Lynx core.
' Hardware emulation, save-state serialization and audio output stay emulator-owned.

Private mLastError         As String
Private mGameTitle         As String
Private mSavesDir          As String
Private mStartupRom        As String
Private mStartupWarning    As String
Private mAudioWarning      As String
Private mNoAudioArg        As Boolean
Private mMuteArg           As Boolean
Private mPersistAudio      As Boolean
Private mFirstAudioCall    As Boolean
Private mMenuReady         As Boolean
Private mOpenedStartupMenu As Boolean
Private mConfiguredW       As Long
Private mConfiguredH       As Long
Private mCycleAccum        As Long
Private mLastShellRotation As Long
Private mUseEmbeddedBios   As Boolean

'================================================
' ShellRotationToInternal
'================================================
Private Function ShellRotationToInternal(ByVal shellMode As Long) As Long
    Select Case shellMode
        Case RETRO_ROT_0: ShellRotationToInternal = 0
        Case RETRO_ROT_90: ShellRotationToInternal = 2
        Case RETRO_ROT_270: ShellRotationToInternal = 1
        Case Else: ShellRotationToInternal = -1
    End Select
End Function

'================================================
' InternalRotationToShell
'================================================
Private Function InternalRotationToShell(ByVal v As Long) As Long
    Select Case v
        Case 0: InternalRotationToShell = RETRO_ROT_0
        Case 1: InternalRotationToShell = RETRO_ROT_270
        Case 2: InternalRotationToShell = RETRO_ROT_90
        Case Else: InternalRotationToShell = RETRO_ROT_AUTO
    End Select
End Function

'================================================
' AutoStatePath
'================================================
Private Function AutoStatePath() As String
    Dim stem As String
    If Len(mSavesDir) = 0 Then mSavesDir = App.Path & "\saves"
    If Not Util_DirExists(mSavesDir) Then MkDir mSavesDir
    stem = Util_SafeStem(Util_NoExt(Util_BaseName(gCartPath)))
    If Len(stem) = 0 Then stem = "cart"
    AutoStatePath = UiSlots_MakePath(mSavesDir, stem, ".auto")
End Function

'================================================
' TempStatePath
'================================================
Private Function TempStatePath() As String
    TempStatePath = App.Path & "\_lnx_state_transfer.tmp"
End Function

'================================================
' MigrateLegacyBindings
' RetroUI v1 stored LNX key bindings as a comma-separated key list; v2 uses
' semicolon-separated per-action entries. Seed the v2 key before the shell
' reads legacy settings so existing v1 bindings survive the upgrade.
'================================================
Private Sub MigrateLegacyBindings()
    Dim legacy As String
    If RetroSettings_HasKey("InputBindings") Then Exit Sub
    If Not RetroSettings_HasKey("Bindings") Then Exit Sub
    legacy = Trim$(RetroSettings_GetString("Bindings", ""))
    If Len(legacy) = 0 Then Exit Sub
    If InStr(1, legacy, ";", vbBinaryCompare) > 0 Then Exit Sub
    If InStr(1, legacy, ",", vbBinaryCompare) = 0 Then Exit Sub
    RetroSettings_SetString "InputBindings", Replace$(legacy, ",", ";")
End Sub

'================================================
' ParseCommandLine
'================================================
Private Sub ParseCommandLine()
    Dim toks() As String
    Dim i      As Long
    Dim a      As String
    Dim rom    As String
    If Len(Command$) = 0 Then Exit Sub
    toks = SplitCommand(Command$)
    For i = 0 To UBound(toks)
        a = toks(i)
        If Len(a) > 0 Then
            If left$(a, 1) = "/" Or left$(a, 1) = "-" Then
                If StrComp(Mid$(a, 2), "mute", vbTextCompare) = 0 Then
                    mMuteArg = True
                ElseIf StrComp(Mid$(a, 2), "noaudio", vbTextCompare) = 0 Then
                    mNoAudioArg = True
                End If
            ElseIf Len(rom) = 0 Then
                rom = a
            End If
        End If
    Next i
    mStartupRom = rom
End Sub

'================================================
' SplitCommand
'================================================
Private Function SplitCommand(ByVal cmd As String) As String()
    Dim i     As Long
    Dim c     As String
    Dim t     As String
    Dim k     As Long
    Dim inQ   As Boolean
    Dim res() As String
    For i = 1 To Len(cmd)
        c = Mid$(cmd, i, 1)
        If c = """" Then
            inQ = Not inQ
        ElseIf c = " " And Not inQ Then
            If Len(t) > 0 Then
                k = k + 1
                ReDim Preserve res(0 To k - 1)
                res(k - 1) = t
                t = ""
            End If
        Else
            t = t & c
        End If
    Next i
    If Len(t) > 0 Then
        k = k + 1
        ReDim Preserve res(0 To k - 1)
        res(k - 1) = t
    End If
    SplitCommand = res
End Function

'================================================
' EmbeddedBiosText
'================================================
Private Function EmbeddedBiosText() As String
    If mUseEmbeddedBios Then
        EmbeddedBiosText = "On"
    Else
        EmbeddedBiosText = "Off"
    End If
End Function

'================================================
' EnsureBiosLoaded
'================================================
Private Function EnsureBiosLoaded() As Boolean
    Dim p       As String
    Dim sErr    As String
    Dim sLoaded As String
    If gBiosValid Then
        EnsureBiosLoaded = True
        Exit Function
    End If
    If mUseEmbeddedBios Then
        If Bus_LoadEmbeddedCleanBios(sErr) Then
            gLoadedBiosPath = "(embedded clean BIOS)"
            EnsureBiosLoaded = True
        Else
            gLastError = sErr
            EnsureBiosLoaded = False
        End If
        Exit Function
    End If
    p = gBootPath
    If Len(p) > 0 Then
        If Util_FileExists(p) Then
            If Emu_LoadBios(p) Then
                EnsureBiosLoaded = True
                Exit Function
            End If
        End If
    End If
    If Len(gBootPath) > 0 Then gBootPath = ""
    If Bios_LoadAutomatic(App.Path, sLoaded, sErr) Then
        EnsureBiosLoaded = True
        Exit Function
    End If
    gLastError = sErr
    EnsureBiosLoaded = False
End Function

'================================================
' StartAudioOutput
'================================================
Private Function StartAudioOutput() As Boolean
    If Not gUseAudio Then Exit Function
    If LnxSound_Init() Then
        StartAudioOutput = True
        Exit Function
    End If
    gLastError = "Audio unavailable: " & LnxSound_ErrorText()
    StartAudioOutput = False
End Function

'================================================
' AdapterSyncPresentationSize
'================================================
Private Sub AdapterSyncPresentationSize()
    Dim rot As Long
    Dim w   As Long
    Dim h   As Long
    rot = Video_EffectiveRotation()
    If rot = 1 Or rot = 2 Then
        w = HANDY_SCREEN_HEIGHT
        h = HANDY_SCREEN_WIDTH
    Else
        w = HANDY_SCREEN_WIDTH
        h = HANDY_SCREEN_HEIGHT
    End If
    If mConfiguredW <> w Or mConfiguredH <> h Then
        RetroVideo_Configure w, h, w, h
        mConfiguredW = w
        mConfiguredH = h
    End If
End Sub

'================================================
' SyncRotationFromShell
'================================================
Private Sub SyncRotationFromShell()
    Dim mode As Long
    mode = RetroShell_GetRotationMode()
    If mode = mLastShellRotation Then Exit Sub
    mLastShellRotation = mode
    gRotationMode = ShellRotationToInternal(mode)
    AdapterSyncPresentationSize
    If gCartLoaded Then
        If Mikie_DisplayDmaEnabled() <> 0 Then Video_CaptureFrameFromRam
    End If
End Sub

'================================================
' ApplyRotationToShell
'================================================
Private Sub ApplyRotationToShell()
    Dim shellMode As Long
    shellMode = InternalRotationToShell(gRotationMode)
    mLastShellRotation = shellMode
    RetroShell_SetRotationMode shellMode
    AdapterSyncPresentationSize
End Sub

'================================================
' LoadCartridge
'================================================
Private Function LoadCartridge(ByVal Path As String) As Boolean
    Dim errTxt   As String
    Dim autoPath As String
    mLastError = ""
    If Not EnsureBiosLoaded() Then
        mLastError = gLastError
        Exit Function
    End If
    If Not Emu_LoadCart(Path, errTxt) Then
        mLastError = errTxt
        Exit Function
    End If
    gCartPath = Path
    gRomDir = FileDirName(Path)
    If Not Util_DirExists(mSavesDir) Then MkDir mSavesDir
    Eeprom_SetSavePath mSavesDir & "\" & Util_SafeStem(Util_NoExt(Util_BaseName(Path))) & ".eep"
    gFrameReady = False
    LnxSound_Clear
    If gAutoResume Then
        autoPath = AutoStatePath()
        If Util_FileExists(autoPath) Then
            If Lnx_StateLoad(autoPath, errTxt) Then LnxSound_Clear
        End If
    End If
    RetroSettings_SetString "LastRom", Path
    mGameTitle = gCartTitle
    ApplyRotationToShell
    If mMenuReady Then EmuAdapter_RefreshMenu
    LoadCartridge = True
End Function

'================================================
' OpenBootFromDialog
'================================================
Private Function OpenBootFromDialog() As Boolean
    Dim p        As String
    Dim filters  As String
    Dim startDir As String
    startDir = App.Path & "\bios"
    If Not Util_DirExists(startDir) Then startDir = App.Path
    filters = "Lynx Boot ROM (*.img;*.rom;*.bin;*.lnx)|*.img;*.rom;*.bin;*.lnx|All files (*.*)|*.*"
    p = UiFileDialog_Open(frmMain.hWnd, startDir, "Load Atari Lynx Boot ROM (512 bytes)", filters, "img")
    If Len(p) = 0 Then Exit Function
    If Emu_LoadBios(p) Then
        gBootPath = p
        RetroSettings_SetString "BootImage", p
        mUseEmbeddedBios = False
        RetroSettings_SetBool "UseEmbeddedBios", False
        If gCartLoaded Then
            Emu_SystemReset
            Eeprom_SetType gCartEepromType
            LnxSound_Clear
        End If
        OpenBootFromDialog = True
    Else
        RetroNotify "Could not load boot ROM: " & gLastError, UI_NOTIFY_ERROR
    End If
End Function

'================================================
' EmuAdapter_GetInfo
'================================================
Public Sub EmuAdapter_GetInfo(ByRef info As RetroEmuInfo)
    info.DeviceName = "Atari Lynx"
    info.ScreenWidth = HANDY_SCREEN_WIDTH
    info.ScreenHeight = HANDY_SCREEN_HEIGHT
    info.aspectW = HANDY_SCREEN_WIDTH
    info.aspectH = HANDY_SCREEN_HEIGHT
    info.TargetFps = 60#
    info.DefaultVolume = 50
    info.DefaultMuted = False
    info.SupportsRotation = True
    info.DefaultRotation = RETRO_ROT_AUTO
    info.RotationModes = RETRO_ROTMODE_AUTO Or RETRO_ROTMODE_0 Or RETRO_ROTMODE_90 Or RETRO_ROTMODE_270
    info.AdapterHandlesRotation = True
    info.SupportsState = True
End Sub

'================================================
' EmuAdapter_Init
'================================================
Public Sub EmuAdapter_Init()
    Dim lastRom   As String
    Dim legacyRot As String
    Dim shellMode As Long
    mLastError = ""
    mStartupWarning = ""
    mAudioWarning = ""
    mGameTitle = ""
    mSavesDir = App.Path & "\saves"
    gRomDir = App.Path & "\roms"
    If Not Util_DirExists(gRomDir) Then gRomDir = App.Path
    UiSlots_EnsureDir mSavesDir
    gTestMode = False
    gContinuousMode = True
    gAudioEnabled = False
    gUseAudio = RetroSettings_GetBool("Audio", True)
    gMuted = False
    gMasterVolume = 50
    gGamepadEnabled = False
    gBilinearFilter = False
    gFullscreenTopmost = False
    gUiSlot = 1
    gAutoResume = RetroSettings_GetBool("AutoResume", True)
    gUiHudEnabled = True
    gUiHudMode = UI_HUD_MODE_COMPACT
    gUiHudCorner = UI_HUD_TL
    gUiNotifyEnabled = True
    gUiPointerMode = UI_POINTER_IDLE
    gLetterboxR = 0: gLetterboxG = 0: gLetterboxB = 0
    mUseEmbeddedBios = RetroSettings_GetBool("UseEmbeddedBios", False)
    legacyRot = Trim$(RetroSettings_GetString("LnxRotation", ""))
    If Len(legacyRot) > 0 Then
        Select Case CLng(Val(legacyRot))
            Case 0: shellMode = RETRO_ROT_0
            Case 1: shellMode = RETRO_ROT_270
            Case 2: shellMode = RETRO_ROT_90
            Case Else: shellMode = RETRO_ROT_AUTO
        End Select
        RetroShell_SetRotationMode shellMode
        RetroSettings_SetLong "Rotation", shellMode
        RetroSettings_SetString "LnxRotation", ""
    End If
    mLastShellRotation = RetroShell_GetRotationMode()
    gRotationMode = ShellRotationToInternal(mLastShellRotation)
    gBootPath = RetroSettings_GetString("BootImage", "")
    MigrateLegacyBindings
    mNoAudioArg = False
    mMuteArg = False
    mStartupRom = ""
    ParseCommandLine
    If mNoAudioArg Then gUseAudio = False
    mPersistAudio = gUseAudio
    Audio_Reset
    Cpu_Init
    Bus_InitMemory
    EnsureBiosLoaded
    If gLastError <> "" Then
        gLastError = ""
    End If
    lastRom = RetroSettings_GetString("LastRom", "")
    If Len(mStartupRom) = 0 And Len(lastRom) > 0 Then
        If Util_FileExists(lastRom) Then mStartupRom = lastRom
    End If
    If Len(mStartupRom) > 0 Then
        If LoadCartridge(mStartupRom) Then
            RetroSettings_SetString "LastRom", mStartupRom
        Else
            mStartupWarning = "Could not load cartridge:" & vbCrLf & mLastError
            mLastError = ""
        End If
    End If
    If gUseAudio Then
        If Not StartAudioOutput() Then
            mAudioWarning = gLastError
            gLastError = ""
        End If
    End If
    mCycleAccum = 0
    mFirstAudioCall = True
    mMenuReady = False
    mOpenedStartupMenu = False
    mConfiguredW = 0
    mConfiguredH = 0
    AdapterSyncPresentationSize
End Sub

'================================================
' EmuAdapter_Register
'================================================
Public Sub EmuAdapter_Register()
    Dim a As Long
    For a = 0 To LNX_BIND_COUNT - 1
        RetroInput_DefineActionAt a, InputActionLabel(a), InputActionIcon(a)
        RetroInput_AddDefaultKey a, InputDefaultKey(a)
    Next a
    RetroInput_AddDefaultPad LNX_BIND_UP, UiGamepad_MakeCode(0, UI_PADCTL_UP)
    RetroInput_AddDefaultPad LNX_BIND_DOWN, UiGamepad_MakeCode(0, UI_PADCTL_DOWN)
    RetroInput_AddDefaultPad LNX_BIND_LEFT, UiGamepad_MakeCode(0, UI_PADCTL_LEFT)
    RetroInput_AddDefaultPad LNX_BIND_RIGHT, UiGamepad_MakeCode(0, UI_PADCTL_RIGHT)
    RetroInput_AddDefaultPad LNX_BIND_A, UiGamepad_MakeCode(0, UI_PADCTL_BTN_BASE + 1)
    RetroInput_AddDefaultPad LNX_BIND_B, UiGamepad_MakeCode(0, UI_PADCTL_BTN_BASE + 2)
    RetroInput_AddDefaultPad LNX_BIND_OPT1, UiGamepad_MakeCode(0, UI_PADCTL_BTN_BASE + 3)
    RetroInput_AddDefaultPad LNX_BIND_OPT2, UiGamepad_MakeCode(0, UI_PADCTL_BTN_BASE + 4)
    RetroInput_AddDefaultPad LNX_BIND_PAUSE, UiGamepad_MakeCode(0, UI_PADCTL_BTN_BASE + 5)
    RetroMenu_AddItem "system", UI_ITEM_ACTION, "open_boot", "Boot Image", "", "Load a 512-byte Atari Lynx boot ROM image", UiIcons_Find("lnx.system.open_boot")
    RetroMenu_AddItem "system", UI_ITEM_TOGGLE, "embedded_bios", "Use Embedded BIOS", EmbeddedBiosText(), "Ignore BIOS files and always use the embedded clean-room fallback BIOS", UiIcons_Find("lnx.system.open_boot")
    mMenuReady = True
End Sub

'================================================
' EmuAdapter_GetMediaFilter
'================================================
Public Function EmuAdapter_GetMediaFilter() As String
    EmuAdapter_GetMediaFilter = "Atari Lynx Cartridges (*.lnx;*.o;*.bin;*.zip)|*.lnx;*.o;*.bin;*.zip|" & _
        "LNX images (*.lnx)|*.lnx|" & _
        "Raw images (*.o;*.bin)|*.o;*.bin|" & _
        "ZIP archives (*.zip)|*.zip|" & _
        "All files (*.*)|*.*"
End Function

'================================================
' EmuAdapter_GetMediaDialogTitle
'================================================
Public Function EmuAdapter_GetMediaDialogTitle() As String
    EmuAdapter_GetMediaDialogTitle = "Load Atari Lynx Cartridge"
End Function

'================================================
' EmuAdapter_GetMediaStartDir
'================================================
Public Function EmuAdapter_GetMediaStartDir() As String
    If Len(gRomDir) > 0 Then
        If Util_DirExists(gRomDir) Then
            EmuAdapter_GetMediaStartDir = gRomDir
            Exit Function
        End If
    End If
    EmuAdapter_GetMediaStartDir = App.Path
End Function

'================================================
' EmuAdapter_GetGameTitle
'================================================
Public Function EmuAdapter_GetGameTitle() As String
    EmuAdapter_GetGameTitle = mGameTitle
End Function

'================================================
' EmuAdapter_LoadMedia
'================================================
Public Function EmuAdapter_LoadMedia(ByVal Path As String) As Boolean
    If LoadCartridge(Path) Then
        EmuAdapter_LoadMedia = True
    Else
        EmuAdapter_LoadMedia = False
    End If
End Function

'================================================
' EmuAdapter_GetMediaHash
'================================================
Public Function EmuAdapter_GetMediaHash() As String
    If gCartLoaded Then EmuAdapter_GetMediaHash = gLoadedMediaHash
End Function

'================================================
' EmuAdapter_Reset
'================================================
Public Sub EmuAdapter_Reset()
    If Not gCartLoaded Then Exit Sub
    Emu_SystemReset
    Eeprom_SetType gCartEepromType
    LnxSound_Clear
    mGameTitle = gCartTitle
    ApplyRotationToShell
    EmuAdapter_RefreshMenu
End Sub

'================================================
' EmuAdapter_RunFrame
'================================================
Public Function EmuAdapter_RunFrame() As Boolean
    Dim cyclesThisTick As Double
    SyncRotationFromShell
    If Not gCartLoaded Then Exit Function
    If Len(mStartupWarning) > 0 Then
        RetroNotify mStartupWarning, UI_NOTIFY_WARN
        mStartupWarning = ""
    End If
    If Len(mAudioWarning) > 0 Then
        RetroNotify mAudioWarning, UI_NOTIFY_WARN
        mAudioWarning = ""
    End If
    Suzy_SetButtonData InputButtonMask()
    mCycleAccum = mCycleAccum + HANDY_SYSTEM_FREQ
    cyclesThisTick = CDbl(mCycleAccum \ 60)
    mCycleAccum = mCycleAccum Mod 60
    If Not Emu_RunCycles(gSystemCycleCount + cyclesThisTick) Then Exit Function
    LnxSound_Service
    If Mikie_DisplayDmaEnabled() <> 0 Then Video_CaptureFrameFromRam
    AdapterSyncPresentationSize
    EmuAdapter_RunFrame = True
End Function

'================================================
' EmuAdapter_GetFrameDib
'================================================
Public Function EmuAdapter_GetFrameDib(ByRef width As Long, ByRef height As Long) As Long
    If Not gFrameReady Then
        width = 0
        height = 0
        EmuAdapter_GetFrameDib = 0
        Exit Function
    End If
    width = gFrameW
    height = gFrameH
    EmuAdapter_GetFrameDib = VarPtr(gLastFrameDib(0))
End Function

'================================================
' EmuAdapter_SaveState
'================================================
Public Function EmuAdapter_SaveState(ByRef Data() As Byte) As Boolean
    Dim tmp    As String
    Dim errTxt As String
    mLastError = ""
    tmp = TempStatePath()
    If Not Lnx_StateSave(tmp) Then
        mLastError = gLastError
        Exit Function
    End If
    If Not ReadWholeFile(tmp, Data, errTxt) Then
        mLastError = "State transfer read failed"
        On Error Resume Next
        Kill tmp
        Exit Function
    End If
    On Error Resume Next
    Kill tmp
    EmuAdapter_SaveState = True
End Function

'================================================
' EmuAdapter_LoadState
'================================================
Public Function EmuAdapter_LoadState(ByRef Data() As Byte) As Boolean
    Dim tmp    As String
    Dim errTxt As String
    Dim lCount As Long
    mLastError = ""
    tmp = TempStatePath()
    lCount = UBound(Data) - LBound(Data) + 1
    If Not WriteWholeFile(tmp, Data, lCount) Then
        mLastError = "State transfer write failed"
        Exit Function
    End If
    If Not Lnx_StateLoad(tmp, errTxt) Then
        mLastError = errTxt
        On Error Resume Next
        Kill tmp
        Exit Function
    End If
    On Error Resume Next
    Kill tmp
    LnxSound_Clear
    mGameTitle = gCartTitle
    ApplyRotationToShell
    EmuAdapter_RefreshMenu
    EmuAdapter_LoadState = True
End Function

'================================================
' EmuAdapter_SetAudio
'================================================
Public Sub EmuAdapter_SetAudio(ByVal volume As Long, ByVal muted As Boolean)
    If volume < 0 Then volume = 0
    If volume > 100 Then volume = 100
    gMasterVolume = volume
    If mFirstAudioCall Then
        mFirstAudioCall = False
        If mMuteArg Then muted = True
    Else
        If mMuteArg And Not muted Then mMuteArg = False
    End If
    gMuted = muted
    If Not gUseAudio Then
        If gLnxAudioOK Then LnxSound_Shutdown
        Exit Sub
    End If
    If gMuted Then
        LnxSound_Clear
        LnxSound_SyncState
        Exit Sub
    End If
    If Not gLnxAudioOK Then
        If StartAudioOutput() Then
            LnxSound_SyncState
            RetroNotify "Audio device enabled", UI_NOTIFY_SUCCESS
        Else
            LnxSound_SyncState
            RetroNotify gLastError, UI_NOTIFY_WARN
        End If
    Else
        LnxSound_SyncState
    End If
End Sub

'================================================
' EmuAdapter_SetPaused
'================================================
Public Sub EmuAdapter_SetPaused(ByVal paused As Boolean)
    If paused Then
        If gUseAudio And gLnxAudioOK Then LnxSound_Clear
    End If
End Sub

'================================================
' EmuAdapter_RefreshMenu
'================================================
Public Sub EmuAdapter_RefreshMenu()
    Dim s As String
    If Not mMenuReady Then Exit Sub
    SyncRotationFromShell
    If gMuted Or mMuteArg Or Not gUseAudio Then s = "Off" Else s = "On"
    RetroMenu_SetValue "audio", "sound", s
    RetroMenu_SetValue "system", "embedded_bios", EmbeddedBiosText()
    If Not gCartLoaded And Not mOpenedStartupMenu Then
        mOpenedStartupMenu = True
        Ui_Open
    End If
End Sub

'================================================
' EmuAdapter_MenuAction
'================================================
Public Function EmuAdapter_MenuAction(ByVal key As String) As Boolean
    Select Case LCase$(key)
        Case "open_boot"
            If OpenBootFromDialog() Then
                EmuAdapter_RefreshMenu
                RetroNotify "Boot image loaded", UI_NOTIFY_SUCCESS
            End If
            EmuAdapter_MenuAction = True
    End Select
End Function

'================================================
' EmuAdapter_MenuChange
'================================================
Public Function EmuAdapter_MenuChange(ByVal key As String, ByVal dir As Long) As Boolean
    Dim sErr As String
    Select Case LCase$(key)
        Case "embedded_bios"
            mUseEmbeddedBios = Not mUseEmbeddedBios
            If mUseEmbeddedBios Then
                If Not Bus_LoadEmbeddedCleanBios(sErr) Then
                    mUseEmbeddedBios = False
                    RetroMenu_SetValue "system", "embedded_bios", EmbeddedBiosText()
                    RetroSettings_SetBool "UseEmbeddedBios", False
                    RetroNotify "Could not load embedded BIOS: " & sErr, UI_NOTIFY_ERROR
                    EmuAdapter_MenuChange = True
                    Exit Function
                End If
                gLoadedBiosPath = "(embedded clean BIOS)"
            Else
                gBiosValid = False
                If Not EnsureBiosLoaded() Then
                    RetroMenu_SetValue "system", "embedded_bios", EmbeddedBiosText()
                    RetroSettings_SetBool "UseEmbeddedBios", mUseEmbeddedBios
                    RetroNotify "Could not load BIOS: " & gLastError, UI_NOTIFY_ERROR
                    EmuAdapter_MenuChange = True
                    Exit Function
                End If
            End If
            RetroSettings_SetBool "UseEmbeddedBios", mUseEmbeddedBios
            If gCartLoaded Then
                Emu_SystemReset
                Eeprom_SetType gCartEepromType
                LnxSound_Clear
            End If
            RetroMenu_SetValue "system", "embedded_bios", EmbeddedBiosText()
            If mUseEmbeddedBios Then
                RetroNotify "Embedded fallback BIOS enabled", UI_NOTIFY_INFO
            Else
                RetroNotify "Embedded fallback BIOS disabled", UI_NOTIFY_INFO
            End If
            EmuAdapter_MenuChange = True
    End Select
End Function

'================================================
' EmuAdapter_GetLastError
'================================================
Public Function EmuAdapter_GetLastError() As String
    EmuAdapter_GetLastError = mLastError
End Function

'================================================
' EmuAdapter_Shutdown
'================================================
Public Sub EmuAdapter_Shutdown()
    On Error Resume Next
    If gCartLoaded And gAutoResume Then
        If Len(mSavesDir) = 0 Then mSavesDir = App.Path & "\saves"
        If Util_DirExists(mSavesDir) Then Lnx_StateSave AutoStatePath()
    End If
    If Eeprom_Dirty() Then Eeprom_Save
    LnxSound_Shutdown
    If Not mNoAudioArg Then RetroSettings_SetBool "Audio", gUseAudio
    RetroSettings_SetBool "AutoResume", gAutoResume
    RetroSettings_SetBool "UseEmbeddedBios", mUseEmbeddedBios
    If Len(gBootPath) > 0 Then RetroSettings_SetString "BootImage", gBootPath
    If Len(gCartPath) > 0 Then RetroSettings_SetString "LastRom", gCartPath
    RetroSettings_Commit
    InputResetAll
End Sub

'================================================
' EmuAdapter_GetTargetFps
'================================================
Public Function EmuAdapter_GetTargetFps() As Double
    EmuAdapter_GetTargetFps = 60#
End Function
