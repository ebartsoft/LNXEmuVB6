Attribute VB_Name = "modLnxInput"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxInput
' Purpose: Lynx control actions backed by RetroUI VB6 v2 shared input state.
' ============================================================================

Public Const LNX_BIND_UP    As Long = 0
Public Const LNX_BIND_DOWN  As Long = 1
Public Const LNX_BIND_LEFT  As Long = 2
Public Const LNX_BIND_RIGHT As Long = 3
Public Const LNX_BIND_A     As Long = 4
Public Const LNX_BIND_B     As Long = 5
Public Const LNX_BIND_OPT1  As Long = 6
Public Const LNX_BIND_OPT2  As Long = 7
Public Const LNX_BIND_PAUSE As Long = 8
Public Const LNX_BIND_COUNT As Long = 9

Private mDefaultTableBuilt                   As Boolean
Private mDefaultKey(0 To LNX_BIND_COUNT - 1) As Long
Private mDefaultsBuilt                       As Boolean

'================================================
' InputEnsureDefaultTable
'================================================
Private Sub InputEnsureDefaultTable()
    If mDefaultTableBuilt Then Exit Sub
    mDefaultKey(LNX_BIND_UP) = vbKeyUp
    mDefaultKey(LNX_BIND_DOWN) = vbKeyDown
    mDefaultKey(LNX_BIND_LEFT) = vbKeyLeft
    mDefaultKey(LNX_BIND_RIGHT) = vbKeyRight
    mDefaultKey(LNX_BIND_A) = vbKeyX
    mDefaultKey(LNX_BIND_B) = vbKeyC
    mDefaultKey(LNX_BIND_OPT1) = vbKey1
    mDefaultKey(LNX_BIND_OPT2) = vbKey2
    mDefaultKey(LNX_BIND_PAUSE) = vbKeyReturn
    mDefaultTableBuilt = True
End Sub

'================================================
' InputDefaultKey
'================================================
Public Function InputDefaultKey(ByVal actionId As Long) As Long
    If actionId < 0 Or actionId >= LNX_BIND_COUNT Then Exit Function
    InputEnsureDefaultTable
    InputDefaultKey = mDefaultKey(actionId)
End Function

'================================================
' InputActionLabel
'================================================
Public Function InputActionLabel(ByVal actionId As Long) As String
    Select Case actionId
        Case LNX_BIND_UP: InputActionLabel = "D-Pad Up"
        Case LNX_BIND_DOWN: InputActionLabel = "D-Pad Down"
        Case LNX_BIND_LEFT: InputActionLabel = "D-Pad Left"
        Case LNX_BIND_RIGHT: InputActionLabel = "D-Pad Right"
        Case LNX_BIND_A: InputActionLabel = "Button A"
        Case LNX_BIND_B: InputActionLabel = "Button B"
        Case LNX_BIND_OPT1: InputActionLabel = "Option 1"
        Case LNX_BIND_OPT2: InputActionLabel = "Option 2"
        Case LNX_BIND_PAUSE: InputActionLabel = "Pause"
        Case Else: InputActionLabel = "Control " & CStr(actionId)
    End Select
End Function

'================================================
' InputActionIcon
'================================================
Public Function InputActionIcon(ByVal actionId As Long) As Long
    Select Case actionId
        Case LNX_BIND_UP: InputActionIcon = UiIcons_Find("input.up")
        Case LNX_BIND_DOWN: InputActionIcon = UiIcons_Find("input.down")
        Case LNX_BIND_LEFT: InputActionIcon = UiIcons_Find("input.left")
        Case LNX_BIND_RIGHT: InputActionIcon = UiIcons_Find("input.right")
        Case LNX_BIND_A: InputActionIcon = UiIcons_Find("input.btn1")
        Case LNX_BIND_B: InputActionIcon = UiIcons_Find("input.btn2")
        Case LNX_BIND_OPT1: InputActionIcon = UiIcons_Find("input.btn3")
        Case LNX_BIND_OPT2: InputActionIcon = UiIcons_Find("input.btn4")
        Case LNX_BIND_PAUSE: InputActionIcon = UiIcons_Find("input.btnstart")
        Case Else: InputActionIcon = UiIcons_Find("input.btnselect")
    End Select
End Function

'================================================
' InputEnsureDefaults
'================================================
Private Sub InputEnsureDefaults()
    Dim a As Long
    If mDefaultsBuilt Then Exit Sub
    If UiBindings_IsBuilt() Then
        mDefaultsBuilt = True
        Exit Sub
    End If
    UiBindings_Init LNX_BIND_COUNT
    InputEnsureDefaultTable
    For a = 0 To LNX_BIND_COUNT - 1
        UiBindings_AddDefault a, mDefaultKey(a)
    Next a
    mDefaultsBuilt = True
End Sub

'================================================
' InputResetBindings
'================================================
Public Sub InputResetBindings()
    InputEnsureDefaults
    UiBindings_ResetDefaults
End Sub

'================================================
' InputResetAll
'================================================
Public Sub InputResetAll()
#If RETROUI_SHELL Then
    RetroInput_ClearState
#Else
    Dim i As Long
    For i = 0 To 255
        gUiKeyState(i) = 0
    Next i
    gUiPadState(0) = 0
    gUiPadState(1) = 0
#End If
End Sub

'================================================
' InputKeyName
'================================================
Public Function InputKeyName(ByVal keyCode As Long) As String
    InputKeyName = UiKeys_Name(keyCode)
End Function

'================================================
' InputKeyReserved
'================================================
Public Function InputKeyReserved(ByVal keyCode As Long) As Boolean
    InputKeyReserved = UiKeys_ReservedControl(keyCode)
End Function

'================================================
' InputKeyInUse
'================================================
Public Function InputKeyInUse(ByVal keyCode As Long) As Boolean
    InputEnsureDefaults
    InputKeyInUse = UiBindings_KeyInUse(keyCode)
End Function

'================================================
' InputRemoveKeyFromAll
'================================================
Public Sub InputRemoveKeyFromAll(ByVal keyCode As Long)
    InputEnsureDefaults
    UiBindings_RemoveKey keyCode
End Sub

'================================================
' InputBindingDisplay
'================================================
Public Function InputBindingDisplay(ByVal actionId As Long) As String
    InputEnsureDefaults
    InputBindingDisplay = UiBindings_Display(actionId)
End Function

'================================================
' InputBindAction
'================================================
Public Sub InputBindAction(ByVal actionId As Long, ByVal keyCode As Long)
    InputEnsureDefaults
    UiBindings_BindAction actionId, keyCode
End Sub

'================================================
' InputBindingsGetString
'================================================
Public Function InputBindingsGetString() As String
    InputEnsureDefaults
    InputBindingsGetString = UiBindings_GetString()
End Function

#If EMU_DEBUG Then
'================================================
' InputSetKey
' Headless test hook: production GUI input updates gUiKeyState in RetroUI.
'================================================
Public Sub InputSetKey(ByVal keyCode As Long, ByVal pressed As Boolean)
    If keyCode <= 0 Or keyCode > 255 Then Exit Sub
    If pressed Then
        gUiKeyState(keyCode And &HFF&) = 1
    Else
        gUiKeyState(keyCode And &HFF&) = 0
    End If
End Sub
#End If

'================================================
' ActionDown
'================================================
Private Function ActionDown(ByVal actionId As Long) As Boolean
#If RETROUI_SHELL Then
    ActionDown = RetroInput_ActionDown(actionId)
#Else
    Dim k As Long
    k = gUiKeyBind(actionId)
    If k = 0 Then Exit Function
    ActionDown = (gUiKeyState(k) <> 0)
#End If
End Function

'================================================
' InputButtonMask
' Returns the Handy/Suzy button mask with D-pad input adjusted for screen rotation.
'================================================
Public Function InputButtonMask() As Long
    Dim up      As Boolean
    Dim dn      As Boolean
    Dim lf      As Boolean
    Dim rt      As Boolean
    Dim rot     As Long
    Dim mask    As Long
    Dim padMask As Long
    up = ActionDown(LNX_BIND_UP)
    dn = ActionDown(LNX_BIND_DOWN)
    lf = ActionDown(LNX_BIND_LEFT)
    rt = ActionDown(LNX_BIND_RIGHT)
#If RETROUI_SHELL = 0 Then
    padMask = gUiPadState(0)
    If (padMask And UI_PAD_UP) <> 0 Then up = True
    If (padMask And UI_PAD_DOWN) <> 0 Then dn = True
    If (padMask And UI_PAD_LEFT) <> 0 Then lf = True
    If (padMask And UI_PAD_RIGHT) <> 0 Then rt = True
#End If
    rot = Video_EffectiveRotation()
    Select Case rot
        Case 1
            Dim t1 As Boolean
            t1 = up: up = lf: lf = dn: dn = rt: rt = t1
        Case 2
            Dim t2 As Boolean
            t2 = up: up = rt: rt = dn: dn = lf: lf = t2
        Case Else
    End Select
    mask = 0
    If up Then mask = mask Or &H40&
    If dn Then mask = mask Or &H80&
    If lf Then mask = mask Or &H10&
    If rt Then mask = mask Or &H20&
    If ActionDown(LNX_BIND_A) Then mask = mask Or &H1&
    If ActionDown(LNX_BIND_B) Then mask = mask Or &H2&
    If ActionDown(LNX_BIND_OPT2) Then mask = mask Or &H4&
    If ActionDown(LNX_BIND_OPT1) Then mask = mask Or &H8&
    If ActionDown(LNX_BIND_PAUSE) Then mask = mask Or &H100&
    InputButtonMask = mask
End Function
