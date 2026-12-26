Attribute VB_Name = "modLnxUiHost"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxUiHost
' Purpose: Headless-only Lynx fixture for the RetroUI v2 legacy menu model test.
' ============================================================================

Public Const LNXUI_ACT_NONE       As Long = 0
Public Const LNXUI_ACT_RESUME     As Long = 1
Public Const LNXUI_ACT_RESET      As Long = 2
Public Const LNXUI_ACT_OPEN       As Long = 3
Public Const LNXUI_ACT_SAVE       As Long = 4
Public Const LNXUI_ACT_LOAD       As Long = 5
Public Const LNXUI_ACT_SHOT       As Long = 6
Public Const LNXUI_ACT_FULLSCREEN As Long = 9
Public Const LNXUI_ACT_EXIT       As Long = 10
Public Const LNXUI_ACT_SYNC_AUDIO As Long = 11
Public Const LNXUI_ACT_OPEN_BOOT  As Long = 12

Public gLnxUiAction     As Long
Public gLnxUiArg        As Long
Private mBuilt          As Boolean
Private mPgMain         As Long
Private mPgState        As Long
Private mPgVideo        As Long
Private mPgAudio        As Long
Private mPgInput        As Long
Private mPgSystem       As Long
Private mPgUi           As Long
Private mItSound        As Long
Private mItVolume       As Long
Private mItFull         As Long
Private mItFullTop      As Long
Private mItBilinear     As Long
Private mItRotation     As Long
Private mItSlot         As Long
Private mItGamepad      As Long
Private mItCartInfo     As Long
Private mItMfrInfo      As Long
Private mItHud          As Long
Private mItHudMode      As Long
Private mItHudCorner    As Long
Private mItNotify       As Long
Private mItPointer      As Long
Private mItLbR          As Long
Private mItLbG          As Long
Private mItLbB          As Long
Private mItUiReset      As Long
Private mHotFirst       As Long
Private mItHotReset     As Long
Private mInputBindFirst As Long
Private mItInputReset   As Long
Private mCaptureKind    As Long
Private mCaptureAction  As Long

'================================================
' SetAction
'================================================
Private Sub SetAction(ByVal act As Long, ByVal arg As Long)
    gLnxUiAction = act
    gLnxUiArg = arg
End Sub

'================================================
' LnxUiHost_TakeAction
'================================================
Public Function LnxUiHost_TakeAction(ByRef arg As Long) As Long
    LnxUiHost_TakeAction = gLnxUiAction
    arg = gLnxUiArg
    gLnxUiAction = LNXUI_ACT_NONE
    gLnxUiArg = 0
End Function

'================================================
' ActionLabel
'================================================
Private Function ActionLabel(ByVal actionId As Long) As String
    Select Case actionId
        Case LNX_BIND_UP: ActionLabel = "D-Pad Up"
        Case LNX_BIND_DOWN: ActionLabel = "D-Pad Down"
        Case LNX_BIND_LEFT: ActionLabel = "D-Pad Left"
        Case LNX_BIND_RIGHT: ActionLabel = "D-Pad Right"
        Case LNX_BIND_A: ActionLabel = "Button A"
        Case LNX_BIND_B: ActionLabel = "Button B"
        Case LNX_BIND_OPT1: ActionLabel = "Option 1"
        Case LNX_BIND_OPT2: ActionLabel = "Option 2"
        Case LNX_BIND_PAUSE: ActionLabel = "Pause"
        Case Else: ActionLabel = "Control " & CStr(actionId)
    End Select
End Function

'================================================
' DeviceTitle
'================================================
Private Function DeviceTitle() As String
    DeviceTitle = "Atari Lynx"
End Function

'================================================
' RotationLabel
'================================================
Private Function RotationLabel(ByVal v As Long) As String
    Select Case v
        Case 0: RotationLabel = "Normal"
        Case 1: RotationLabel = "Left"
        Case 2: RotationLabel = "Right"
        Case Else: RotationLabel = "Auto"
    End Select
End Function

'================================================
' LnxUiHost_Build
'================================================
Public Sub LnxUiHost_Build()
    Dim p                                  As Long
    Dim a                                  As Long
    Dim act                                As Long
    Dim bindIcons(0 To LNX_BIND_COUNT - 1) As Long
    Dim hotIcons(0 To UI_HOT_COUNT - 1)    As Long
    If gUiSlot < 1 Or gUiSlot > 5 Then gUiSlot = 1
    gLnxUiAction = LNXUI_ACT_NONE
    gLnxUiArg = 0
    mCaptureKind = 0
    mCaptureAction = -1
    Ui_Reset
    Ui_SetTitle DeviceTitle()
    bindIcons(0) = UiIcons_Find("input.up")
    bindIcons(1) = UiIcons_Find("input.down")
    bindIcons(2) = UiIcons_Find("input.left")
    bindIcons(3) = UiIcons_Find("input.right")
    bindIcons(4) = UiIcons_Find("input.btn1")
    bindIcons(5) = UiIcons_Find("input.btn2")
    bindIcons(6) = UiIcons_Find("input.btn3")
    bindIcons(7) = UiIcons_Find("input.btn4")
    bindIcons(8) = UiIcons_Find("input.btnstart")
    hotIcons(0) = UiIcons_Find("ui.hot_0")
    hotIcons(1) = UiIcons_Find("ui.hot_1")
    hotIcons(2) = UiIcons_Find("ui.hot_2")
    hotIcons(3) = UiIcons_Find("ui.hot_3")
    hotIcons(4) = UiIcons_Find("ui.hot_4")
    hotIcons(5) = UiIcons_Find("ui.hot_5")
    hotIcons(6) = UiIcons_Find("ui.hot_6")
    hotIcons(7) = UiIcons_Find("ui.hot_7")
    hotIcons(8) = UiIcons_Find("ui.hot_8")
    hotIcons(9) = UiIcons_Find("ui.hud")
    p = Ui_AddPage("main", "Main Menu", "Main")
    mPgMain = p
    Ui_AddItem p, UI_ITEM_ACTION, "resume", "Resume", "", "Return to the game", UiIcons_Find("main.resume"), True
    Ui_AddItem p, UI_ITEM_ACTION, "reset", "Reset", "", "Restart the emulated machine", UiIcons_Find("main.reset"), True
    Ui_AddItem p, UI_ITEM_ACTION, "open", "Open Media", "", "Load a game image or archive", UiIcons_Find("main.open"), True
    Ui_AddItem p, UI_ITEM_ACTION, "shot", "Screenshot", "", "Save a BMP screenshot of the game frame", UiIcons_Find("main.shot"), True
    Ui_AddItem p, UI_ITEM_ACTION, "exit", "Exit", "", "Close the emulator", UiIcons_Find("main.exit"), True
    p = Ui_AddPage("state", "Save States", "State")
    mPgState = p
    mItSlot = Ui_AddItem(p, UI_ITEM_CHOICE, "slot", "State Slot", "Slot 1", "Select save slot 1-5", UiIcons_Find("state.slot"), True)
    Ui_AddItem p, UI_ITEM_ACTION, "save", "Save State", "", "Save to the selected slot", UiIcons_Find("state.save"), True
    Ui_AddItem p, UI_ITEM_ACTION, "load", "Load State", "", "Load from the selected slot", UiIcons_Find("state.load"), True
    p = Ui_AddPage("video", "Video", "Video")
    mPgVideo = p
    mItFull = Ui_AddItem(p, UI_ITEM_TOGGLE, "fullscreen", "Fullscreen", "Off", "Toggle fullscreen display", UiIcons_Find("video.fullscreen"), True)
    mItFullTop = Ui_AddItem(p, UI_ITEM_TOGGLE, "full_topmost", "Fullscreen Topmost", "Off", "Keep fullscreen window above other windows", UiIcons_Find("video.full_topmost"), True)
    mItBilinear = Ui_AddItem(p, UI_ITEM_TOGGLE, "bilinear", "Bilinear Filter", "Off", "Smooth game image with bilinear filter", UiIcons_Find("video.bilinear"), True)
    mItRotation = Ui_AddItem(p, UI_ITEM_CHOICE, "rotation", "Screen Rotation", "Auto", "Auto follows the cartridge; or force Normal, Left or Right", UiIcons_Find("ui.hud_corner"), True)
    p = Ui_AddPage("audio", "Audio", "Audio")
    mPgAudio = p
    mItSound = Ui_AddItem(p, UI_ITEM_TOGGLE, "sound", "Sound", "On", "Toggle stereo audio output", UiIcons_Find("audio.sound"), True)
    mItVolume = Ui_AddItem(p, UI_ITEM_RANGE, "volume", "Volume", "85%", "Left/right adjust volume by 5", UiIcons_Find("audio.volume"), True)
    p = Ui_AddPage("input", "Input", "Input")
    mPgInput = p
    For a = 0 To LNX_BIND_COUNT - 1
        Ui_AddItem p, UI_ITEM_KEY, "bind_" & CStr(a), ActionLabel(a), InputBindingDisplay(a), "Press Enter to rebind selected control", bindIcons(a), True
    Next a
    mInputBindFirst = Ui_FindItem(p, "bind_0")
    mItInputReset = Ui_AddItem(p, UI_ITEM_ACTION, "reset_defaults", "Reset Defaults", "", _
                               "Restore default keyboard bindings", UiIcons_Find("input.reset_defaults"), True)
    p = Ui_AddPage("system", "System", "System")
    mPgSystem = p
    mItGamepad = Ui_AddItem(p, UI_ITEM_TOGGLE, "gamepad", "Gamepad", "Off", "Enable the first winmm gamepad (A/B/Option/Pause and D-pad)", UiIcons_Find("system.gamepad"), True)
    Ui_AddItem p, UI_ITEM_ACTION, "open_boot", "Boot Image", "", "Load a 512-byte Atari Lynx boot ROM image", UiIcons_Find("main.open"), True
    mItCartInfo = Ui_AddItem(p, UI_ITEM_INFO, "cart_info", "Cartridge", "", "Loaded cartridge title and checksum", UiIcons_Find("lnx.system.cart_info"), True)
    mItMfrInfo = Ui_AddItem(p, UI_ITEM_INFO, "mfr_info", "Manufacturer", "", "Publisher or image type", UiIcons_Find("ui.notify"), True)
    Ui_AddItem p, UI_ITEM_INFO, "hw_info", "Hardware", "Lynx (65C02 + Mikey + Suzy)", "Atari Lynx handheld: 65C02, Mikey and Suzy at 16 MHz master clock", UiIcons_Find("ui.notify"), True
    p = Ui_AddPage("ui", "RetroUI Settings", "UI")
    mPgUi = p
    mItHud = Ui_AddItem(p, UI_ITEM_TOGGLE, "hud", "Info Overlay", "On", "Show FPS and status badge over the game", UiIcons_Find("ui.hud"), True)
    mItHudMode = Ui_AddItem(p, UI_ITEM_CHOICE, "hud_mode", "Overlay Mode", "Compact", "Compact: FPS; detailed: adds device and title; clear: plain text", UiIcons_Find("ui.hud_mode"), True)
    mItHudCorner = Ui_AddItem(p, UI_ITEM_CHOICE, "hud_corner", "Overlay Corner", "Top Left", "Where to place the RetroUI info badge", UiIcons_Find("ui.hud_corner"), True)
    mItNotify = Ui_AddItem(p, UI_ITEM_TOGGLE, "notify", "Notifications", "On", "Show RetroUI notifications during gameplay", UiIcons_Find("ui.notify"), True)
    mItPointer = Ui_AddItem(p, UI_ITEM_CHOICE, "pointer", "Mouse Pointer", "Idle", "Never: always visible; idle: hides after 3s; always: hidden", UiIcons_Find("ui.hud_corner"), True)
    mItLbR = Ui_AddItem(p, UI_ITEM_RANGE, "lb_r", "Letterbox R", "0", "Red channel of the letterbox background", UiIcons_Find("ui.lb_r"), True)
    mItLbG = Ui_AddItem(p, UI_ITEM_RANGE, "lb_g", "Letterbox G", "0", "Green channel of the letterbox background", UiIcons_Find("ui.lb_g"), True)
    mItLbB = Ui_AddItem(p, UI_ITEM_RANGE, "lb_b", "Letterbox B", "0", "Blue channel of the letterbox background", UiIcons_Find("ui.lb_b"), True)
    For a = 0 To UI_HOT_COUNT - 1
        act = UiHotkeys_DisplayAction(a)
        Ui_AddItem p, UI_ITEM_KEY, "hot_" & CStr(act), UiHotkeys_ActionLabel(act), UiHotkeys_KeyName(UiHotkeys_GetKey(act)), "Press Enter to rebind RetroUI key", hotIcons(act), True
    Next a
    mItHotReset = Ui_AddItem(p, UI_ITEM_ACTION, "hot_reset", "Reset Hotkeys", "", "Restore default RetroUI shortcuts", UiIcons_Find("ui.hot_reset"), True)
    mItUiReset = Ui_AddItem(p, UI_ITEM_ACTION, "ui_reset", "Reset UI Defaults", "", "Reset RetroUI overlay, pointer, colors and hotkeys", UiIcons_Find("input.reset_defaults"), True)
    mHotFirst = Ui_FindItem(mPgUi, "hot_" & CStr(UiHotkeys_DisplayAction(0)))
    mBuilt = True
    LnxUiHost_Refresh
End Sub

'================================================
' LnxUiHost_Init
'================================================
Public Sub LnxUiHost_Init()
    If Not mBuilt Then LnxUiHost_Build
End Sub

'================================================
' HudModeLabel
'================================================
Private Function HudModeLabel(ByVal v As Long) As String
    If v = UI_HUD_MODE_DETAILED Then
        HudModeLabel = "Detailed"
    ElseIf v = UI_HUD_MODE_CLEAR Then
        HudModeLabel = "Clear"
    Else
        HudModeLabel = "Compact"
    End If
End Function

'================================================
' HudCornerLabel
'================================================
Private Function HudCornerLabel(ByVal v As Long) As String
    Select Case v
        Case UI_HUD_TR: HudCornerLabel = "Top Right"
        Case UI_HUD_BL: HudCornerLabel = "Bottom Left"
        Case UI_HUD_BR: HudCornerLabel = "Bottom Right"
        Case Else: HudCornerLabel = "Top Left"
    End Select
End Function

'================================================
' PointerModeLabel
'================================================
Private Function PointerModeLabel(ByVal v As Long) As String
    If v = UI_POINTER_NEVER Then
        PointerModeLabel = "Never"
    ElseIf v = UI_POINTER_ALWAYS Then
        PointerModeLabel = "Always"
    Else
        PointerModeLabel = "Idle"
    End If
End Function

'================================================
' LnxUiHost_ApplyPointerSettings
'================================================
Public Sub LnxUiHost_ApplyPointerSettings()
    UiPointer_SetMode gUiPointerMode
End Sub

'================================================
' LnxUiHost_ApplyHudSettings
'================================================
Public Sub LnxUiHost_ApplyHudSettings()
    Ui_HudSetEnabled gUiHudEnabled
    If gUiHudCorner < 0 Or gUiHudCorner >= UI_HUD_CORNER_COUNT Then gUiHudCorner = UI_HUD_TL
    Ui_HudSetCorner gUiHudCorner
    If gUiHudMode < 0 Or gUiHudMode >= UI_HUD_MODE_COUNT Then gUiHudMode = UI_HUD_MODE_COMPACT
    Ui_HudSetMode gUiHudMode
End Sub

'================================================
' LnxUiHost_ToggleHud
'================================================
Public Sub LnxUiHost_ToggleHud(ByVal announce As Boolean, ByVal nowMs As Long)
    gUiHudEnabled = Not gUiHudEnabled
    LnxUiHost_ApplyHudSettings
    If announce Then
        If gUiHudEnabled Then
            LnxUiHost_Notify "Info Overlay enabled", UI_NOTIFY_INFO, nowMs
        Else
            LnxUiHost_Notify "Info Overlay disabled", UI_NOTIFY_INFO, nowMs
        End If
    End If
End Sub

'================================================
' LnxUiHost_ApplyBackColor
'================================================
Public Sub LnxUiHost_ApplyBackColor()
    If gLetterboxR < 0 Then gLetterboxR = 0
    If gLetterboxR > 255 Then gLetterboxR = 255
    If gLetterboxG < 0 Then gLetterboxG = 0
    If gLetterboxG > 255 Then gLetterboxG = 255
    If gLetterboxB < 0 Then gLetterboxB = 0
    If gLetterboxB > 255 Then gLetterboxB = 255
    UiPresent_SetBackColor gLetterboxR, gLetterboxG, gLetterboxB
End Sub

'================================================
' LnxUiHost_Refresh
'================================================
Public Sub LnxUiHost_Refresh()
    Dim s As String
    Dim a As Long
    If Not mBuilt Then Exit Sub
    Ui_SetTitle DeviceTitle()
    If gUseAudio Then
        Ui_SetItemEnabled mPgAudio, mItSound, True
        If gMuted Then s = "Off" Else s = "On"
    Else
        Ui_SetItemEnabled mPgAudio, mItSound, False
        s = "Off"
    End If
    Ui_SetItemValue mPgAudio, mItSound, s
    Ui_SetItemValue mPgAudio, mItVolume, CStr(gMasterVolume) & "%"
    If UiFullscreen_IsActive() Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItFull, s
    If gFullscreenTopmost Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItFullTop, s
    If gBilinearFilter Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItBilinear, s
    Ui_SetItemValue mPgVideo, mItRotation, RotationLabel(gRotationMode)
    Ui_SetItemValue mPgState, mItSlot, "Slot " & CStr(gUiSlot)
    If gGamepadEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgSystem, mItGamepad, s
    If gCartLoaded Then
        Ui_SetItemValue mPgSystem, mItCartInfo, Left$(gCartTitle, 26)
        Ui_SetItemValue mPgSystem, mItMfrInfo, Left$(gCartManufacturer, 26)
    Else
        Ui_SetItemValue mPgSystem, mItCartInfo, "No cartridge loaded"
        Ui_SetItemValue mPgSystem, mItMfrInfo, "-"
    End If
    For a = 0 To LNX_BIND_COUNT - 1
        Ui_SetItemValue mPgInput, mInputBindFirst + a, InputBindingDisplay(a)
    Next a
    If gUiHudEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgUi, mItHud, s
    Ui_SetItemValue mPgUi, mItHudMode, HudModeLabel(gUiHudMode)
    Ui_SetItemValue mPgUi, mItHudCorner, HudCornerLabel(gUiHudCorner)
    If gUiNotifyEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgUi, mItNotify, s
    Ui_SetItemValue mPgUi, mItPointer, PointerModeLabel(gUiPointerMode)
    Ui_SetItemValue mPgUi, mItLbR, CStr(gLetterboxR)
    Ui_SetItemValue mPgUi, mItLbG, CStr(gLetterboxG)
    Ui_SetItemValue mPgUi, mItLbB, CStr(gLetterboxB)
    For a = 0 To UI_HOT_COUNT - 1
        Ui_SetItemValue mPgUi, mHotFirst + a, UiHotkeys_KeyName(UiHotkeys_GetKey(UiHotkeys_DisplayAction(a)))
    Next a
    LnxUiHost_ApplyHudSettings
    LnxUiHost_ApplyBackColor
End Sub

'================================================
' LnxUiHost_UpdateHud
'================================================
Public Sub LnxUiHost_UpdateHud(ByVal fps As Double, ByVal paused As Boolean)
    Dim s     As String
    Dim title As String
    LnxUiHost_ApplyHudSettings
    Ui_HudClearLines
    s = Format$(fps, "0.0") & " FPS"
    If paused Then s = s & "  Paused"
    If gUiHudMode = UI_HUD_MODE_DETAILED Then
        If gMuted Then s = s & "  Mute" Else s = s & "  Vol " & CStr(gMasterVolume) & "%"
        Ui_HudSetLine 0, s
        Ui_HudSetLine 1, DeviceTitle()
        If gCartLoaded Then title = gCartTitle Else title = "No cartridge"
        If Len(title) > 24 Then title = Left$(title, 21) & "..."
        Ui_HudSetLine 2, title
    Else
        If gMuted Then s = s & "  Mute"
        Ui_HudSetLine 0, s
    End If
End Sub

'================================================
' LnxUiHost_Notify
'================================================
Public Sub LnxUiHost_Notify(ByVal msg As String, ByVal kind As Long, ByVal nowMs As Long)
    If gUiNotifyEnabled Then Ui_Notify msg, kind, nowMs
End Sub

'================================================
' LnxUiHost_NotifyScreenshot
'================================================
Public Sub LnxUiHost_NotifyScreenshot(ByVal ok As Boolean, ByVal nowMs As Long)
    If Not gUiNotifyEnabled Then Exit Sub
    If ok Then
        Ui_Notify "Screenshot saved", UI_NOTIFY_SCREENSHOT, nowMs
    Else
        Ui_Notify "Screenshot failed", UI_NOTIFY_ERROR, nowMs
    End If
End Sub

'================================================
' LnxUiHost_NotifyTimeLeft
'================================================
Public Function LnxUiHost_NotifyTimeLeft(ByVal nowMs As Long) As Long
    If Not gUiNotifyEnabled Then Exit Function
    LnxUiHost_NotifyTimeLeft = Ui_NotifyTimeLeft(nowMs)
End Function

'================================================
' LnxUiHost_CaptureBackdrop
'================================================
Public Sub LnxUiHost_CaptureBackdrop()
    Dim x   As Long
    Dim y   As Long
    Dim sx  As Long
    Dim sy  As Long
    Dim i   As Long
    Dim pix As Long
    Dim r   As Long
    Dim g   As Long
    Dim b   As Long
    If Not gCartLoaded Or gFrameW < 8 Or gFrameH < 8 Then
        gUiHasBackdrop = False
        Exit Sub
    End If
    For y = 0 To UI_H - 1
        sy = (y * gFrameH) \ UI_H
        For x = 0 To UI_W - 1
            sx = (x * gFrameW) \ UI_W
            i = sy * gFrameW + sx
            pix = gLastFrameDib(i)
            r = ((pix \ 65536) And &HFF&) \ 4
            g = ((pix \ 256) And &HFF&) \ 4
            b = (pix And &HFF&) \ 4
            gUiBackdrop(y * UI_W + x) = r * 65536 + g * 256 + b
        Next x
    Next y
    gUiHasBackdrop = True
End Sub

'================================================
' LnxUiHost_OpenMenu
'================================================
Public Sub LnxUiHost_OpenMenu()
    LnxUiHost_Init
    LnxUiHost_Refresh
    LnxUiHost_CaptureBackdrop
    mCaptureKind = 0
    mCaptureAction = -1
    Ui_Open
End Sub

'================================================
' LnxUiHost_KeyAction
'================================================
Public Function LnxUiHost_KeyAction(ByVal keyCode As Long, ByVal shift As Long, ByRef action As Long) As Boolean
    LnxUiHost_KeyAction = UiKeys_ActionForKey(keyCode, shift, action)
End Function

'================================================
' LnxUiHost_CaptureKey
'================================================
Public Function LnxUiHost_CaptureKey(ByVal keyCode As Long, ByVal nowMs As Long) As Boolean
    Dim nm As String
    If Not Ui_IsCapturing() Then Exit Function
    LnxUiHost_CaptureKey = True
    If keyCode = 27 Then
        Ui_EndKeyCapture
        mCaptureKind = 0
        mCaptureAction = -1
        LnxUiHost_Notify "Rebind cancelled", UI_NOTIFY_INFO, nowMs
        LnxUiHost_Refresh
        Exit Function
    End If
    If mCaptureKind = 2 Then
        If UiHotkeys_KeyReserved(keyCode) Then
            LnxUiHost_Notify "Key reserved by menu shortcut", UI_NOTIFY_WARN, nowMs
            Exit Function
        End If
        If InputKeyInUse(keyCode) Then
            LnxUiHost_Notify "Key used by emulator control", UI_NOTIFY_WARN, nowMs
            Exit Function
        End If
        If mCaptureAction >= 0 And mCaptureAction < UI_HOT_COUNT Then
            UiHotkeys_SetKey mCaptureAction, keyCode
            nm = UiHotkeys_KeyName(keyCode)
            Ui_EndKeyCapture
            LnxUiHost_Refresh
            LnxUiHost_Notify "Bound " & UiHotkeys_ActionLabel(mCaptureAction) & " to " & nm, UI_NOTIFY_SUCCESS, nowMs
            mCaptureKind = 0
            mCaptureAction = -1
        End If
        Exit Function
    End If
    If InputKeyReserved(keyCode) Then
        LnxUiHost_Notify "Key reserved by system shortcut", UI_NOTIFY_WARN, nowMs
        Exit Function
    End If
    If UiHotkeys_KeyInUse(keyCode) Then
        LnxUiHost_Notify "Key used by RetroUI hotkey", UI_NOTIFY_WARN, nowMs
        Exit Function
    End If
    If InputKeyInUse(keyCode) Then
        LnxUiHost_Notify "Key used by another control", UI_NOTIFY_WARN, nowMs
        Exit Function
    End If
    If mCaptureAction >= 0 And mCaptureAction < LNX_BIND_COUNT Then
        InputBindAction mCaptureAction, keyCode
        nm = InputKeyName(keyCode)
        Ui_EndKeyCapture
        LnxUiHost_Refresh
        LnxUiHost_Notify "Bound " & ActionLabel(mCaptureAction) & " to " & nm, UI_NOTIFY_SUCCESS, nowMs
        mCaptureKind = 0
        mCaptureAction = -1
    End If
End Function

'================================================
' OnOffWord
'================================================
Private Function OnOffWord(ByVal v As Boolean) As String
    If v Then OnOffWord = "enabled" Else OnOffWord = "disabled"
End Function

'================================================
' LnxUiHost_ProcessRequests
'================================================
Public Sub LnxUiHost_ProcessRequests()
    Dim req As Long
    Dim pg  As Long
    Dim it  As Long
    Dim dir As Long
    Dim key As String
    If Not mBuilt Then Exit Sub
    Do While Ui_NextRequest(req, pg, it, dir)
        If req = UI_REQ_PAGE Then
            LnxUiHost_Refresh
        ElseIf req = UI_REQ_ACTIVATE Or req = UI_REQ_CHANGE Then
            If pg = mPgInput Then
                HandleInputRequest req, it
            ElseIf pg = mPgUi Then
                HandleUiRequest req, it, dir
            Else
                key = LCase$(Ui_GetItemKey(pg, it))
                HandleItem key, req, dir
            End If
        End If
    Loop
    LnxUiHost_Refresh
End Sub

'================================================
' HandleInputRequest
'================================================
Private Sub HandleInputRequest(ByVal req As Long, ByVal it As Long)
    Dim a As Long
    If it >= mInputBindFirst And it < mInputBindFirst + LNX_BIND_COUNT Then
        a = it - mInputBindFirst
        If req = UI_REQ_ACTIVATE Then
            mCaptureKind = 1
            mCaptureAction = a
            Ui_BeginKeyCapture ActionLabel(a), InputBindingDisplay(a)
        End If
    ElseIf it = mItInputReset Then
        If req = UI_REQ_ACTIVATE Then
            InputResetBindings
            LnxUiHost_Refresh
            LnxUiHost_Notify "Default bindings restored", UI_NOTIFY_SUCCESS, timeGetTime()
        End If
    End If
End Sub

'================================================
' ResetUiHotkeys
'================================================
Private Sub ResetUiHotkeys()
    Dim a As Long
    Dim k As Long
    UiHotkeys_Reset
    For a = 0 To UI_HOT_COUNT - 1
        k = UiHotkeys_GetKey(a)
        If k <> 0 Then InputRemoveKeyFromAll k
    Next a
End Sub

'================================================
' HandleUiRequest
'================================================
Private Sub HandleUiRequest(ByVal req As Long, ByVal it As Long, ByVal dir As Long)
    Dim key As String
    If it >= mHotFirst And it < mHotFirst + UI_HOT_COUNT Then
        If req = UI_REQ_ACTIVATE Then
            mCaptureKind = 2
            mCaptureAction = UiHotkeys_DisplayAction(it - mHotFirst)
            If mCaptureAction < 0 Then Exit Sub
            Ui_BeginKeyCapture UiHotkeys_ActionLabel(mCaptureAction), UiHotkeys_KeyName(UiHotkeys_GetKey(mCaptureAction))
        End If
        Exit Sub
    End If
    If it = mItHotReset Then
        If req = UI_REQ_ACTIVATE Then
            ResetUiHotkeys
            LnxUiHost_Refresh
            LnxUiHost_Notify "Default hotkeys restored", UI_NOTIFY_SUCCESS, timeGetTime()
        End If
        Exit Sub
    End If
    key = LCase$(Ui_GetItemKey(mPgUi, it))
    HandleItem key, req, dir
End Sub

'================================================
' HandleItem
'================================================
Private Sub HandleItem(ByVal key As String, ByVal req As Long, ByVal dir As Long)
    Dim v As Long
    Select Case key
        Case "resume"
            Ui_Close
            SetAction LNXUI_ACT_RESUME, 0
        Case "reset"
            Ui_Close
            SetAction LNXUI_ACT_RESET, 0
        Case "open"
            SetAction LNXUI_ACT_OPEN, 0
        Case "shot"
            SetAction LNXUI_ACT_SHOT, 0
        Case "exit"
            SetAction LNXUI_ACT_EXIT, 0
        Case "slot"
            v = gUiSlot
            If dir < 0 Then
                v = v - 1
                If v < 1 Then v = 5
            Else
                v = v + 1
                If v > 5 Then v = 1
            End If
            gUiSlot = v
        Case "save"
            SetAction LNXUI_ACT_SAVE, gUiSlot
        Case "load"
            SetAction LNXUI_ACT_LOAD, gUiSlot
        Case "sound"
            If gUseAudio Then
                gMuted = Not gMuted
                SetAction LNXUI_ACT_SYNC_AUDIO, 0
            End If
        Case "volume"
            If req = UI_REQ_CHANGE Then
                v = gMasterVolume + dir * 5
                If v < 0 Then v = 0
                If v > 100 Then v = 100
            Else
                v = gMasterVolume + 5
                If v > 100 Then v = 0
            End If
            gMasterVolume = v
            SetAction LNXUI_ACT_SYNC_AUDIO, 0
        Case "fullscreen"
            SetAction LNXUI_ACT_FULLSCREEN, 0
        Case "full_topmost"
            gFullscreenTopmost = Not gFullscreenTopmost
            UiFullscreen_SetTopmost gFullscreenTopmost
        Case "bilinear"
            gBilinearFilter = Not gBilinearFilter
        Case "rotation"
            v = gRotationMode
            If req = UI_REQ_CHANGE And dir < 0 Then v = v - 1 Else v = v + 1
            If v < -1 Then v = 2
            If v > 2 Then v = -1
            gRotationMode = v
            LnxUiHost_Notify "Rotation: " & RotationLabel(v), UI_NOTIFY_INFO, timeGetTime()
        Case "gamepad"
            gGamepadEnabled = Not gGamepadEnabled
            LnxUiHost_Notify "Gamepad " & OnOffWord(gGamepadEnabled), UI_NOTIFY_INFO, timeGetTime()
        Case "open_boot"
            SetAction LNXUI_ACT_OPEN_BOOT, 0
        Case "hud"
            LnxUiHost_ToggleHud False, 0
        Case "hud_mode"
            v = gUiHudMode
            If req = UI_REQ_CHANGE And dir < 0 Then
                v = v - 1
                If v < 0 Then v = UI_HUD_MODE_COUNT - 1
            Else
                v = v + 1
                If v >= UI_HUD_MODE_COUNT Then v = 0
            End If
            gUiHudMode = v
            LnxUiHost_ApplyHudSettings
        Case "hud_corner"
            v = gUiHudCorner
            If req = UI_REQ_CHANGE And dir < 0 Then
                v = v - 1
                If v < 0 Then v = UI_HUD_CORNER_COUNT - 1
            Else
                v = v + 1
                If v >= UI_HUD_CORNER_COUNT Then v = 0
            End If
            gUiHudCorner = v
            LnxUiHost_ApplyHudSettings
        Case "notify"
            gUiNotifyEnabled = Not gUiNotifyEnabled
            If Not gUiNotifyEnabled Then Ui_NotifyClear
        Case "pointer"
            v = gUiPointerMode
            If req = UI_REQ_CHANGE And dir < 0 Then
                v = v - 1
                If v < 0 Then v = UI_POINTER_COUNT - 1
            Else
                v = v + 1
                If v >= UI_POINTER_COUNT Then v = 0
            End If
            gUiPointerMode = v
            LnxUiHost_ApplyPointerSettings
        Case "lb_r"
            v = gLetterboxR
            If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
            If v < 0 Then v = 0
            If v > 255 Then v = 255
            gLetterboxR = v
            LnxUiHost_ApplyBackColor
        Case "lb_g"
            v = gLetterboxG
            If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
            If v < 0 Then v = 0
            If v > 255 Then v = 255
            gLetterboxG = v
            LnxUiHost_ApplyBackColor
        Case "lb_b"
            v = gLetterboxB
            If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
            If v < 0 Then v = 0
            If v > 255 Then v = 255
            gLetterboxB = v
            LnxUiHost_ApplyBackColor
        Case "ui_reset"
            If req = UI_REQ_ACTIVATE Then
                gUiHudEnabled = True
                gUiHudMode = UI_HUD_MODE_COMPACT
                gUiHudCorner = UI_HUD_TL
                gUiNotifyEnabled = True
                gUiPointerMode = UI_POINTER_IDLE
                gLetterboxR = 0
                gLetterboxG = 0
                gLetterboxB = 0
                ResetUiHotkeys
                LnxUiHost_ApplyHudSettings
                LnxUiHost_ApplyPointerSettings
                LnxUiHost_ApplyBackColor
                LnxUiHost_Notify "RetroUI defaults restored", UI_NOTIFY_SUCCESS, timeGetTime()
            End If
    End Select
End Sub
