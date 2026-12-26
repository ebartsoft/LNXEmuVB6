Attribute VB_Name = "modLnxSuzy"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxSuzy
' Purpose: Suzy sprite engine, collision detection, math coprocessor and
'          cartridge/joystick ports.
' Modeled on Handy (zlib licence, Copyright (c) 2004 K. Wilkins).
' ============================================================================

Private Const SPR_RDWR_CYC           As Long = 3
Private Const LINE_END               As Long = &H80&
Private Const SR_TMPADR              As Long = 0
Private Const SR_TILTACUM            As Long = 1
Private Const SR_HOFF                As Long = 2
Private Const SR_VOFF                As Long = 3
Private Const SR_VIDBAS              As Long = 4
Private Const SR_COLLBAS             As Long = 5
Private Const SR_SCBNEXT             As Long = 8
Private Const SR_SPRDLINE            As Long = 9
Private Const SR_HPOSSTRT            As Long = 10
Private Const SR_VPOSSTRT            As Long = 11
Private Const SR_SPRHSIZ             As Long = 12
Private Const SR_SPRVSIZ             As Long = 13
Private Const SR_STRETCH             As Long = 14
Private Const SR_TILT                As Long = 15
Private Const SR_SPRDOFF             As Long = 16
Private Const SR_COLLOFF             As Long = 18
Private Const SR_VSIZACUM            As Long = 19
Private Const SR_HSIZOFF             As Long = 20
Private Const SR_VSIZOFF             As Long = 21
Private Const SR_SCBADR              As Long = 22
Private Const SR_MATHD               As Long = &H52
Private Const SR_MATHC               As Long = &H53
Private Const SR_MATHB               As Long = &H54
Private Const SR_MATHA               As Long = &H55
Private Const SR_MATHP               As Long = &H56
Private Const SR_MATHN               As Long = &H57
Private Const SR_MATHH               As Long = &H60
Private Const SR_MATHG               As Long = &H61
Private Const SR_MATHF               As Long = &H62
Private Const SR_MATHE               As Long = &H63
Private Const SR_MATHM               As Long = &H6C
Private Const SR_MATHL               As Long = &H6D
Private Const SR_MATHK               As Long = &H6E
Private Const SR_MATHJ               As Long = &H6F
Private Const SR_SPRCTL0             As Long = &H80
Private Const SR_SPRCTL1             As Long = &H81
Private Const SR_SPRCOLL             As Long = &H82
Private Const SR_SPRINIT             As Long = &H83
Private Const SR_SUZYHREV            As Long = &H88
Private Const SR_SUZYBUSEN           As Long = &H90
Private Const SR_SPRGO               As Long = &H91
Private Const SR_SPRSYS              As Long = &H92
Private Const SR_JOYSTICK            As Long = &HB0
Private Const SR_SWITCHES            As Long = &HB1
Private Const SR_RCART0              As Long = &HB2
Private Const SR_RCART1              As Long = &HB3
Private Const SR_LEDS                As Long = &HC0
Private Const SR_PPPORTSTAT          As Long = &HC2
Private Const SR_PPPORTDATA          As Long = &HC3
Private Const SR_HOWIE               As Long = &HC4
Private Const SPRITE_BG_SHADOW       As Long = 0
Private Const SPRITE_BG_NONCOLLIDE   As Long = 1
Private Const SPRITE_BOUNDARY_SHADOW As Long = 2
Private Const SPRITE_BOUNDARY        As Long = 3
Private Const SPRITE_NORMAL          As Long = 4
Private Const SPRITE_NONCOLLIDE      As Long = 5
Private Const SPRITE_XOR_SHADOW      As Long = 6
Private Const SPRITE_SHADOW          As Long = 7
Private Const LINE_ERROR             As Long = 0
Private Const LINE_ABS_LITERAL       As Long = 1
Private Const LINE_LITERAL           As Long = 2
Private Const LINE_PACKED            As Long = 3

Private sReg(0 To 23)         As Long
Private sHSizAcum             As Long
Private sCyclesUsed           As Long
Private sMathABCD             As Long
Private sMathEFGH             As Long
Private sMathJKLM             As Long
Private sMathNP               As Long
Private sMathABSign           As Long
Private sMathCDSign           As Long
Private sMathEFGHSign         As Long
Private sSprSysMathbit        As Long
Private sSprSysMathInProgress As Long
Private sSprCtl0Type          As Long
Private sSprCtl0VFlip         As Long
Private sSprCtl0HFlip         As Long
Private sSprCtl0PixelBits     As Long
Private sSprCtl1StartLeft     As Long
Private sSprCtl1StartUp       As Long
Private sSprCtl1SkipSprite    As Long
Private sSprCtl1ReloadPalette As Long
Private sSprCtl1ReloadDepth   As Long
Private sSprCtl1Sizing        As Long
Private sSprCtl1Literal       As Long
Private sSprCollNumber        As Long
Private sSprCollCollide       As Long
Private sSprSysStopOnCurrent  As Long
Private sSprSysLeftHand       As Long
Private sSprSysVStretch       As Long
Private sSprSysNoCollide      As Long
Private sSprSysAccumulate     As Long
Private sSprSysSignedMath     As Long
Private sSprSysStatus         As Long
Private sSprSysUnsafeAccess   As Long
Private sSprSysLastCarry      As Long
Private sSuzyBusEn            As Long
Private sSprInit              As Long
Private sSprGo                As Long
Private sEverOn               As Long
Private sPenIndex(0 To 15)    As Long
Private sLineType             As Long
Private sLineShiftRegCount    As Long
Private sLineShiftReg         As Long
Private sLineRepeatCount      As Long
Private sLinePixel            As Long
Private sLinePacketBitsLeft   As Long
Private sCollision            As Long
Private sLineBaseAddress      As Long
Private sLineCollisionAddress As Long
Private sJoystick             As Long
Private sSwitches             As Long

'================================================
' Suzy_Reset
' Reset and public state helpers.
'================================================
Public Sub Suzy_Reset()
    Dim i As Long
    For i = 0 To 23
        sReg(i) = 0
    Next i
    sReg(SR_HSIZOFF) = &H7F&
    sReg(SR_VSIZOFF) = &H7F&
    sHSizAcum = 0
    sCyclesUsed = 0
    sMathABCD = -1
    sMathEFGH = -1
    sMathJKLM = -1
    sMathNP = &HFFFF&
    sMathABSign = 1
    sMathCDSign = 1
    sMathEFGHSign = 1
    sSprSysMathbit = 0
    sSprSysMathInProgress = 0
    sSprCtl0Type = 0
    sSprCtl0VFlip = 0
    sSprCtl0HFlip = 0
    sSprCtl0PixelBits = 0
    sSprCtl1StartLeft = 0
    sSprCtl1StartUp = 0
    sSprCtl1SkipSprite = 0
    sSprCtl1ReloadPalette = 0
    sSprCtl1ReloadDepth = 0
    sSprCtl1Sizing = 0
    sSprCtl1Literal = 0
    sSprCollNumber = 0
    sSprCollCollide = 0
    sSprSysStopOnCurrent = 0
    sSprSysLeftHand = 0
    sSprSysVStretch = 0
    sSprSysNoCollide = 0
    sSprSysAccumulate = 0
    sSprSysSignedMath = 0
    sSprSysStatus = 0
    sSprSysUnsafeAccess = 0
    sSprSysLastCarry = 0
    sSuzyBusEn = 0
    sSprInit = 0
    sSprGo = 0
    sEverOn = 0
    For i = 0 To 15
        sPenIndex(i) = i
    Next i
    sLineType = LINE_ERROR
    sLineShiftRegCount = 0
    sLineShiftReg = 0
    sLineRepeatCount = 0
    sLinePixel = 0
    sLinePacketBitsLeft = 0
    sCollision = 0
    sLineBaseAddress = 0
    sLineCollisionAddress = 0
    sJoystick = 0
    sSwitches = 0
End Sub

'================================================
' Suzy_SetButtonData
'================================================
Public Sub Suzy_SetButtonData(ByVal data As Long)
    sJoystick = data And &HFF&
    sSwitches = ShrU(data, 8) And &HFF&
End Sub

'================================================
' Suzy_GetButtonData
'================================================
Public Function Suzy_GetButtonData() As Long
    Suzy_GetButtonData = (sJoystick And &HFF&) Or ((sSwitches And &HFF&) * &H100&)
End Function

'================================================
' GetByte32
'================================================
Private Function GetByte32(ByVal v As Long, ByVal idx As Long) As Long
    GetByte32 = ShrU(v, idx * 8) And &HFF&
End Function

'================================================
' SetByte32
'================================================
Private Function SetByte32(ByVal v As Long, ByVal idx As Long, ByVal b As Long) As Long
    Dim mask As Long
    Dim part As Long
    Select Case idx
        Case 0: mask = &HFF&
        Case 1: mask = &HFF00&
        Case 2: mask = &HFF0000
        Case Else: mask = &H7F000000 Or &H80000000
    End Select
    part = Shl32(b And &HFF&, idx * 8)
    SetByte32 = (v And (mask Xor -1)) Or part
End Function

'================================================
' Suzy_DoMathMultiply
'================================================
Private Sub Suzy_DoMathMultiply()
    Dim ab   As Long
    Dim cd   As Long
    Dim prod As Double
    sSprSysMathbit = 0
    ab = ShrU(sMathABCD, 16) And &HFFFF&
    cd = sMathABCD And &HFFFF&
    prod = CDbl(ab) * CDbl(cd)
    sMathEFGH = ToI32(prod)
    If sSprSysSignedMath <> 0 Then
        sMathEFGHSign = sMathABSign + sMathCDSign
        If sMathEFGHSign = 0 Then
            sMathEFGH = ToI32(-U32(sMathEFGH))
        End If
    End If
    If sSprSysAccumulate <> 0 Then
        sMathJKLM = Add32(sMathJKLM, sMathEFGH)
    End If
End Sub

'================================================
' Suzy_DoMathDivide
'================================================
Private Sub Suzy_DoMathDivide()
    Dim dividend As Double
    Dim divisor  As Double
    Dim q        As Double
    Dim r        As Double
    sSprSysMathbit = 0
    divisor = CDbl(sMathNP And &HFFFF&)
    If divisor <> 0# Then
        dividend = U32(sMathEFGH)
        q = Int(dividend / divisor)
        r = dividend - q * divisor
        sMathABCD = ToI32(q)
        sMathJKLM = ToI32(r)
    Else
        sMathABCD = -1
        sMathJKLM = 0
        sSprSysMathbit = 1
    End If
End Sub

'================================================
' Suzy_MathWriteByte
'================================================
Private Sub Suzy_MathWriteByte(ByVal r As Long, ByVal data As Long)
    Dim cd   As Long
    Dim ab   As Long
    Dim conv As Long
    Select Case r
        Case SR_MATHD
            sMathABCD = SetByte32(sMathABCD, 0, data)
            Suzy_PokeInternal SR_MATHC, 0
        Case SR_MATHC
            sMathABCD = SetByte32(sMathABCD, 1, data)
            If sSprSysSignedMath <> 0 Then
                cd = sMathABCD And &HFFFF&
                If ((cd - 1) And &H8000&) <> 0 Then
                    conv = ((cd Xor &HFFFF&) + 1) And &HFFFF&
                    sMathCDSign = -1
                    sMathABCD = (sMathABCD And &HFFFF0000) Or conv
                Else
                    sMathCDSign = 1
                End If
            End If
        Case SR_MATHB
            sMathABCD = SetByte32(sMathABCD, 2, data)
            sMathABCD = SetByte32(sMathABCD, 3, 0)
        Case SR_MATHA
            sMathABCD = SetByte32(sMathABCD, 3, data)
            If sSprSysSignedMath <> 0 Then
                ab = ShrU(sMathABCD, 16) And &HFFFF&
                If ((ab - 1) And &H8000&) <> 0 Then
                    conv = ((ab Xor &HFFFF&) + 1) And &HFFFF&
                    sMathABSign = -1
                    sMathABCD = (sMathABCD And &HFFFF&) Or Shl32(conv, 16)
                Else
                    sMathABSign = 1
                End If
            End If
            Suzy_DoMathMultiply
        Case SR_MATHP
            sMathNP = SetByte32(sMathNP, 0, data)
            sMathNP = SetByte32(sMathNP, 1, 0)
        Case SR_MATHN
            sMathNP = SetByte32(sMathNP, 1, data)
        Case SR_MATHH
            sMathEFGH = SetByte32(sMathEFGH, 0, data)
            sMathEFGH = SetByte32(sMathEFGH, 1, 0)
        Case SR_MATHG
            sMathEFGH = SetByte32(sMathEFGH, 1, data)
        Case SR_MATHF
            sMathEFGH = SetByte32(sMathEFGH, 2, data)
            sMathEFGH = SetByte32(sMathEFGH, 3, 0)
        Case SR_MATHE
            sMathEFGH = SetByte32(sMathEFGH, 3, data)
            Suzy_DoMathDivide
        Case SR_MATHM
            sMathJKLM = SetByte32(sMathJKLM, 0, data)
            sMathJKLM = SetByte32(sMathJKLM, 1, 0)
            sSprSysMathbit = 0
        Case SR_MATHL
            sMathJKLM = SetByte32(sMathJKLM, 1, data)
        Case SR_MATHK
            sMathJKLM = SetByte32(sMathJKLM, 2, data)
            sMathJKLM = SetByte32(sMathJKLM, 3, 0)
        Case SR_MATHJ
            sMathJKLM = SetByte32(sMathJKLM, 3, data)
    End Select
End Sub

'================================================
' Suzy_MathReadByte
'================================================
Private Function Suzy_MathReadByte(ByVal r As Long) As Long
    Select Case r
        Case SR_MATHD: Suzy_MathReadByte = GetByte32(sMathABCD, 0)
        Case SR_MATHC: Suzy_MathReadByte = GetByte32(sMathABCD, 1)
        Case SR_MATHB: Suzy_MathReadByte = GetByte32(sMathABCD, 2)
        Case SR_MATHA: Suzy_MathReadByte = GetByte32(sMathABCD, 3)
        Case SR_MATHP: Suzy_MathReadByte = GetByte32(sMathNP, 0)
        Case SR_MATHN: Suzy_MathReadByte = GetByte32(sMathNP, 1)
        Case SR_MATHH: Suzy_MathReadByte = GetByte32(sMathEFGH, 0)
        Case SR_MATHG: Suzy_MathReadByte = GetByte32(sMathEFGH, 1)
        Case SR_MATHF: Suzy_MathReadByte = GetByte32(sMathEFGH, 2)
        Case SR_MATHE: Suzy_MathReadByte = GetByte32(sMathEFGH, 3)
        Case SR_MATHM: Suzy_MathReadByte = GetByte32(sMathJKLM, 0)
        Case SR_MATHL: Suzy_MathReadByte = GetByte32(sMathJKLM, 1)
        Case SR_MATHK: Suzy_MathReadByte = GetByte32(sMathJKLM, 2)
        Case SR_MATHJ: Suzy_MathReadByte = GetByte32(sMathJKLM, 3)
        Case Else: Suzy_MathReadByte = 0
    End Select
End Function

'================================================
' Suzy_LineGetBits
'================================================
Private Function Suzy_LineGetBits(ByVal bits As Long) As Long
    Dim retval As Long
    Dim b0     As Long
    Dim b1     As Long
    Dim b2     As Long
    If sLinePacketBitsLeft <= bits Then
        Suzy_LineGetBits = 0
        Exit Function
    End If
    If sLineShiftRegCount < bits Then
        b0 = gRam(sReg(SR_TMPADR) And &HFFFF&)
        sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 1) And &HFFFF&
        b1 = gRam(sReg(SR_TMPADR) And &HFFFF&)
        sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 1) And &HFFFF&
        b2 = gRam(sReg(SR_TMPADR) And &HFFFF&)
        sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 1) And &HFFFF&
        sLineShiftReg = Shl32(sLineShiftReg, 24) Or (b0 * &H10000) Or (b1 * &H100&) Or b2
        sLineShiftRegCount = sLineShiftRegCount + 24
        sCyclesUsed = sCyclesUsed + 3 * SPR_RDWR_CYC
    End If
    retval = ShrU(sLineShiftReg, sLineShiftRegCount - bits)
    retval = retval And ((2 ^ bits) - 1)
    sLineShiftRegCount = sLineShiftRegCount - bits
    sLinePacketBitsLeft = sLinePacketBitsLeft - bits
    Suzy_LineGetBits = retval
End Function

'================================================
' Suzy_LineInit
'================================================
Private Function Suzy_LineInit(ByVal voff As Long) As Long
    Dim offset As Long
    sLineShiftReg = 0
    sLineShiftRegCount = 0
    sLineRepeatCount = 0
    sLinePixel = 0
    sLineType = LINE_ERROR
    sLinePacketBitsLeft = &HFFFF&
    sReg(SR_TMPADR) = sReg(SR_SPRDLINE)
    offset = Suzy_LineGetBits(8)
    sLinePacketBitsLeft = (offset - 1) * 8
    If sSprCtl1Literal <> 0 Then
        sLineType = LINE_ABS_LITERAL
        If sSprCtl0PixelBits <> 0 Then
            sLineRepeatCount = ((offset - 1) * 8) \ sSprCtl0PixelBits
        End If
    End If
    If voff > 101 Then voff = 0
    sLineBaseAddress = (sReg(SR_VIDBAS) + voff * (HANDY_SCREEN_WIDTH \ 2)) And &HFFFF&
    sLineCollisionAddress = (sReg(SR_COLLBAS) + voff * (HANDY_SCREEN_WIDTH \ 2)) And &HFFFF&
    Suzy_LineInit = offset
End Function

'================================================
' Suzy_LineGetPixel
'================================================
Private Function Suzy_LineGetPixel() As Long
    Dim literal As Long
    If sLineRepeatCount = 0 Then
        If sLineType <> LINE_ABS_LITERAL Then
            literal = Suzy_LineGetBits(1)
            If literal <> 0 Then
                sLineType = LINE_LITERAL
            Else
                sLineType = LINE_PACKED
            End If
        End If
        Select Case sLineType
            Case LINE_ABS_LITERAL
                sLinePixel = LINE_END
                Suzy_LineGetPixel = sLinePixel
                Exit Function
            Case LINE_LITERAL
                sLineRepeatCount = Suzy_LineGetBits(4) + 1
            Case LINE_PACKED
                sLineRepeatCount = Suzy_LineGetBits(4)
                If sLineRepeatCount = 0 Then
                    sLinePixel = LINE_END
                Else
                    sLinePixel = sPenIndex(Suzy_LineGetBits(sSprCtl0PixelBits) And &HF&)
                End If
                sLineRepeatCount = sLineRepeatCount + 1
            Case Else
                Suzy_LineGetPixel = 0
                Exit Function
        End Select
    End If
    If sLinePixel <> LINE_END Then
        sLineRepeatCount = sLineRepeatCount - 1
        Select Case sLineType
            Case LINE_ABS_LITERAL
                sLinePixel = Suzy_LineGetBits(sSprCtl0PixelBits)
                If sLineRepeatCount = 0 And sLinePixel = 0 Then
                    sLinePixel = LINE_END
                Else
                    sLinePixel = sPenIndex(sLinePixel And &HF&)
                End If
            Case LINE_LITERAL
                sLinePixel = sPenIndex(Suzy_LineGetBits(sSprCtl0PixelBits) And &HF&)
            Case LINE_PACKED
            Case Else
                Suzy_LineGetPixel = 0
                Exit Function
        End Select
    End If
    Suzy_LineGetPixel = sLinePixel
End Function

'================================================
' Suzy_PaintSprites
'================================================
Public Function Suzy_PaintSprites() As Long
#If EMU_DEBUG Then
    Dim tProf0 As Double
    tProf0 = ProfNow()
#End If
    Dim sprcount      As Long
    Dim data          As Long
    Dim everonscreen  As Long
    Dim enableSizing  As Boolean
    Dim enableStretch As Boolean
    Dim enableTilt    As Boolean
    Dim screenHStart  As Long
    Dim screenHEnd    As Long
    Dim screenVStart  As Long
    Dim screenVEnd    As Long
    Dim worldHMid     As Long
    Dim worldVMid     As Long
    Dim superclip     As Boolean
    Dim quadrant      As Long
    Dim hsign         As Long
    Dim vsign         As Long
    Dim loopQ         As Long
    Dim spriteV       As Long
    Dim spriteH       As Long
    Dim doRender      As Boolean
    Dim modquad       As Long
    Dim pixelHeight   As Long
    Dim pixelWidth    As Long
    Dim pixel         As Long
    Dim hoff          As Long
    Dim voff          As Long
    Dim hloop         As Long
    Dim vloop         As Long
    Dim onscreen      As Boolean
    Dim vquadoff      As Long
    Dim hquadoff      As Long
    Dim doff          As Long
    Dim coldep        As Long
    Dim coldat        As Long
    Dim tmp           As Long
    Dim sprType       As Long
    Dim collEnabled   As Boolean
    Dim collNum       As Long
    Dim addr          As Long
    Dim dest          As Long
    Dim coll          As Long
    Dim lineBase      As Long
    Dim lineCollBase  As Long
    Dim hcur          As Long
    Dim firstI        As Long
    Dim lastI         As Long
    sCyclesUsed = 0
    If sSuzyBusEn = 0 Or sSprGo = 0 Then
        Suzy_PaintSprites = 0
        Exit Function
    End If
    sprcount = 0
    Do
        everonscreen = 0
        If (sReg(SR_SCBNEXT) And &HFF00&) = 0 Then
            sSprSysStatus = 0
            sSprGo = 0
#If EMU_DEBUG Then
            gProfSuzy = gProfSuzy + (ProfNow() - tProf0)
#End If
            Exit Do
        Else
            sSprSysStatus = 1
        End If
        sReg(SR_TMPADR) = sReg(SR_SCBNEXT)
        sReg(SR_SCBADR) = sReg(SR_SCBNEXT)
        data = Bus_PeekRAM(sReg(SR_TMPADR))
        sSprCtl0Type = data And 7
        sSprCtl0VFlip = data And &H10&
        sSprCtl0HFlip = data And &H20&
        sSprCtl0PixelBits = (ShrU(data, 6) And 3) + 1
        sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 1) And &HFFFF&
        data = Bus_PeekRAM(sReg(SR_TMPADR))
        sSprCtl1StartLeft = data And 1
        sSprCtl1StartUp = data And 2
        sSprCtl1SkipSprite = data And 4
        sSprCtl1ReloadPalette = data And 8
        sSprCtl1ReloadDepth = ShrU(data, 4) And 3
        sSprCtl1Sizing = data And &H40&
        sSprCtl1Literal = data And &H80&
        sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 1) And &HFFFF&
        data = Bus_PeekRAM(sReg(SR_TMPADR))
        sSprCollNumber = data And &HF&
        sSprCollCollide = data And &H20&
        sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 1) And &HFFFF&
        sReg(SR_SCBNEXT) = Bus_PeekRAMW(sReg(SR_TMPADR))
        sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
        sCyclesUsed = sCyclesUsed + 5 * SPR_RDWR_CYC
        sCollision = 0
        If sSprCtl1SkipSprite = 0 Then
            sReg(SR_SPRDLINE) = Bus_PeekRAMW(sReg(SR_TMPADR))
            sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
            sReg(SR_HPOSSTRT) = Bus_PeekRAMW(sReg(SR_TMPADR))
            sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
            sReg(SR_VPOSSTRT) = Bus_PeekRAMW(sReg(SR_TMPADR))
            sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
            sCyclesUsed = sCyclesUsed + 6 * SPR_RDWR_CYC
            enableSizing = False
            enableStretch = False
            enableTilt = False
            Select Case sSprCtl1ReloadDepth
                Case 1
                    enableSizing = True
                    sReg(SR_SPRHSIZ) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sReg(SR_SPRVSIZ) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sCyclesUsed = sCyclesUsed + 4 * SPR_RDWR_CYC
                Case 2
                    enableSizing = True
                    enableStretch = True
                    sReg(SR_SPRHSIZ) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sReg(SR_SPRVSIZ) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sReg(SR_STRETCH) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sCyclesUsed = sCyclesUsed + 6 * SPR_RDWR_CYC
                Case 3
                    enableSizing = True
                    enableStretch = True
                    enableTilt = True
                    sReg(SR_SPRHSIZ) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sReg(SR_SPRVSIZ) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sReg(SR_STRETCH) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sReg(SR_TILT) = Bus_PeekRAMW(sReg(SR_TMPADR))
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 2) And &HFFFF&
                    sCyclesUsed = sCyclesUsed + 8 * SPR_RDWR_CYC
                Case Else
            End Select
            If sSprCtl1ReloadPalette = 0 Then
                For tmp = 0 To 7
                    data = gRam(sReg(SR_TMPADR) And &HFFFF&)
                    sReg(SR_TMPADR) = (sReg(SR_TMPADR) + 1) And &HFFFF&
                    sPenIndex(tmp * 2) = ShrU(data, 4) And &HF&
                    sPenIndex(tmp * 2 + 1) = data And &HF&
                Next tmp
                sCyclesUsed = sCyclesUsed + 8 * SPR_RDWR_CYC
            End If
            sprType = sSprCtl0Type
            collEnabled = (sSprCollCollide = 0 And sSprSysNoCollide = 0)
            collNum = sSprCollNumber
            screenHStart = Signed16(sReg(SR_HOFF))
            screenHEnd = screenHStart + HANDY_SCREEN_WIDTH
            screenVStart = Signed16(sReg(SR_VOFF))
            screenVEnd = screenVStart + HANDY_SCREEN_HEIGHT
            worldHMid = screenHStart + (HANDY_SCREEN_WIDTH \ 2)
            worldVMid = screenVStart + (HANDY_SCREEN_HEIGHT \ 2)
            superclip = False
            If Signed16(sReg(SR_HPOSSTRT)) < screenHStart Or Signed16(sReg(SR_HPOSSTRT)) >= screenHEnd Then superclip = True
            If Signed16(sReg(SR_VPOSSTRT)) < screenVStart Or Signed16(sReg(SR_VPOSSTRT)) >= screenVEnd Then superclip = True
            If sSprCtl1StartLeft <> 0 Then
                If sSprCtl1StartUp <> 0 Then quadrant = 2 Else quadrant = 3
            Else
                If sSprCtl1StartUp <> 0 Then quadrant = 1 Else quadrant = 0
            End If
            For loopQ = 0 To 3
                spriteV = Signed16(sReg(SR_VPOSSTRT))
                spriteH = Signed16(sReg(SR_HPOSSTRT))
                doRender = False
                If quadrant = 0 Or quadrant = 1 Then hsign = 1 Else hsign = -1
                If quadrant = 0 Or quadrant = 3 Then vsign = 1 Else vsign = -1
                If sSprCtl0VFlip <> 0 Then vsign = -vsign
                If sSprCtl0HFlip <> 0 Then hsign = -hsign
                If loopQ = 0 Then
                    vquadoff = vsign
                    hquadoff = hsign
                End If
                If superclip Then
                    modquad = quadrant
                    If sSprCtl0VFlip <> 0 Then
                        Select Case modquad
                            Case 0: modquad = 1
                            Case 1: modquad = 0
                            Case 2: modquad = 3
                            Case 3: modquad = 2
                        End Select
                    End If
                    If sSprCtl0HFlip <> 0 Then
                        Select Case modquad
                            Case 0: modquad = 3
                            Case 1: modquad = 2
                            Case 2: modquad = 1
                            Case 3: modquad = 0
                        End Select
                    End If
                    Select Case modquad
                        Case 3
                            If (spriteH >= screenHStart Or spriteH <= worldHMid) And (spriteV < screenVEnd Or spriteV >= worldVMid) Then doRender = True
                        Case 2
                            If (spriteH >= screenHStart Or spriteH <= worldHMid) And (spriteV >= screenVStart Or spriteV <= worldVMid) Then doRender = True
                        Case 1
                            If (spriteH < screenHEnd Or spriteH >= worldHMid) And (spriteV >= screenVStart Or spriteV <= worldVMid) Then doRender = True
                        Case Else
                            If (spriteH < screenHEnd Or spriteH >= worldHMid) And (spriteV < screenVEnd Or spriteV >= worldVMid) Then doRender = True
                    End Select
                Else
                    doRender = True
                End If
                If doRender Then
                    voff = Signed16(sReg(SR_VPOSSTRT)) - screenVStart
                    sReg(SR_TILTACUM) = 0
                    If vsign = 1 Then
                        sReg(SR_VSIZACUM) = sReg(SR_VSIZOFF)
                    Else
                        sReg(SR_VSIZACUM) = 0
                    End If
                    If vsign <> vquadoff Then voff = voff + vsign
                    Do
                        sReg(SR_VSIZACUM) = (sReg(SR_VSIZACUM) + sReg(SR_SPRVSIZ)) And &HFFFF&
                        pixelHeight = ShrU(sReg(SR_VSIZACUM), 8)
                        sReg(SR_VSIZACUM) = sReg(SR_VSIZACUM) And &HFF&
                        doff = Suzy_LineInit(0)
                        sReg(SR_SPRDOFF) = doff
                        If doff = 1 Then
                            sReg(SR_SPRDLINE) = (sReg(SR_SPRDLINE) + doff) And &HFFFF&
                            Exit Do
                        End If
                        If doff = 0 Then
                            loopQ = 4
                            Exit Do
                        End If
                        For vloop = 0 To pixelHeight - 1
                            If vsign = 1 And voff >= HANDY_SCREEN_HEIGHT Then Exit For
                            If vsign = -1 And voff < 0 Then Exit For
                            If voff >= 0 And voff < HANDY_SCREEN_HEIGHT Then
                                tmp = Signed8(ShrU(sReg(SR_TILTACUM), 8) And &HFF&)
                                sReg(SR_HPOSSTRT) = (sReg(SR_HPOSSTRT) + tmp) And &HFFFF&
                                sReg(SR_TILTACUM) = sReg(SR_TILTACUM) And &HFF&
                                hoff = Signed16(sReg(SR_HPOSSTRT)) - screenHStart
                                sHSizAcum = sReg(SR_HSIZOFF)
                                If hsign <> hquadoff Then hoff = hoff + hsign
                                Suzy_LineInit voff
                                lineBase = sLineBaseAddress
                                lineCollBase = sLineCollisionAddress
                                onscreen = False
                                Do
                                    pixel = Suzy_LineGetPixel()
                                    If pixel = LINE_END Then Exit Do
                                    sHSizAcum = (sHSizAcum + sReg(SR_SPRHSIZ)) And &HFFFF&
                                    pixelWidth = ShrU(sHSizAcum, 8)
                                    sHSizAcum = sHSizAcum And &HFF&
                                    If sprType = SPRITE_BG_NONCOLLIDE Or sprType = SPRITE_NONCOLLIDE Or sprType = SPRITE_NORMAL Then
                                        If hsign = 1 Then
                                            firstI = 0
                                            If hoff < 0 Then firstI = -hoff
                                            lastI = pixelWidth - 1
                                            If hoff + lastI >= HANDY_SCREEN_WIDTH Then lastI = HANDY_SCREEN_WIDTH - 1 - hoff
                                        Else
                                            firstI = 0
                                            If hoff > HANDY_SCREEN_WIDTH - 1 Then firstI = hoff - (HANDY_SCREEN_WIDTH - 1)
                                            lastI = pixelWidth - 1
                                            If hoff < lastI Then lastI = hoff
                                        End If
                                        If firstI <= lastI Then
                                            If (sprType = SPRITE_NONCOLLIDE Or sprType = SPRITE_NORMAL) And pixel = 0 Then
                                            Else
                                                hcur = hoff + firstI * hsign
                                                For hloop = firstI To lastI
                                                    If sprType = SPRITE_BG_NONCOLLIDE Or pixel <> 0 Then
                                                        addr = (lineBase + (hcur \ 2)) And &HFFFF&
                                                        dest = gRam(addr)
                                                        If (hcur And 1) = 0 Then
                                                            dest = (dest And &HF&) Or ((pixel And &HF&) * 16)
                                                        Else
                                                            dest = (dest And &HF0&) Or (pixel And &HF&)
                                                        End If
                                                        gRam(addr) = CByte(dest)
                                                        sCyclesUsed = sCyclesUsed + 6
                                                    End If
                                                    If sprType = SPRITE_NORMAL And collEnabled Then
                                                        addr = (lineCollBase + (hcur \ 2)) And &HFFFF&
                                                        coll = gRam(addr)
                                                        If (hcur And 1) = 0 Then coll = ShrU(coll, 4) And &HF& Else coll = coll And &HF&
                                                        sCyclesUsed = sCyclesUsed + 3
                                                        If coll > sCollision Then sCollision = coll
                                                        dest = gRam(addr)
                                                        If (hcur And 1) = 0 Then
                                                            dest = (dest And &HF&) Or ((collNum And &HF&) * 16)
                                                        Else
                                                            dest = (dest And &HF0&) Or (collNum And &HF&)
                                                        End If
                                                        gRam(addr) = CByte(dest)
                                                        sCyclesUsed = sCyclesUsed + 6
                                                    End If
                                                    hcur = hcur + hsign
                                                Next hloop
                                            End If
                                            onscreen = True
                                            everonscreen = 1
                                        End If
                                        If firstI <= lastI Or Not onscreen Then hoff = hoff + hsign * pixelWidth
                                    ElseIf sprType = SPRITE_BG_SHADOW Then
                                        For hloop = 0 To pixelWidth - 1
                                            If hoff >= 0 And hoff < HANDY_SCREEN_WIDTH Then
                                                addr = (lineBase + (hoff \ 2)) And &HFFFF&
                                                dest = gRam(addr)
                                                If (hoff And 1) = 0 Then
                                                    dest = (dest And &HF&) Or ((pixel And &HF&) * 16)
                                                Else
                                                    dest = (dest And &HF0&) Or (pixel And &HF&)
                                                End If
                                                gRam(addr) = CByte(dest)
                                                sCyclesUsed = sCyclesUsed + 6
                                                If collEnabled And pixel <> &HE& Then
                                                    addr = (lineCollBase + (hoff \ 2)) And &HFFFF&
                                                    dest = gRam(addr)
                                                    If (hoff And 1) = 0 Then
                                                        dest = (dest And &HF&) Or ((collNum And &HF&) * 16)
                                                    Else
                                                        dest = (dest And &HF0&) Or (collNum And &HF&)
                                                    End If
                                                    gRam(addr) = CByte(dest)
                                                    sCyclesUsed = sCyclesUsed + 6
                                                End If
                                                onscreen = True
                                                everonscreen = 1
                                            Else
                                                If onscreen Then Exit For
                                            End If
                                            hoff = hoff + hsign
                                        Next hloop
                                    ElseIf sprType = SPRITE_BOUNDARY_SHADOW Then
                                        For hloop = 0 To pixelWidth - 1
                                            If hoff >= 0 And hoff < HANDY_SCREEN_WIDTH Then
                                                If pixel <> 0 And pixel <> &HE& And pixel <> &HF& Then
                                                    addr = (lineBase + (hoff \ 2)) And &HFFFF&
                                                    dest = gRam(addr)
                                                    If (hoff And 1) = 0 Then
                                                        dest = (dest And &HF&) Or ((pixel And &HF&) * 16)
                                                    Else
                                                        dest = (dest And &HF0&) Or (pixel And &HF&)
                                                    End If
                                                    gRam(addr) = CByte(dest)
                                                    sCyclesUsed = sCyclesUsed + 6
                                                End If
                                                If pixel <> 0 And pixel <> &HE& Then
                                                    If collEnabled Then
                                                        addr = (lineCollBase + (hoff \ 2)) And &HFFFF&
                                                        dest = gRam(addr)
                                                        If (hoff And 1) = 0 Then coll = ShrU(dest, 4) And &HF& Else coll = dest And &HF&
                                                        sCyclesUsed = sCyclesUsed + 3
                                                        If coll > sCollision Then sCollision = coll
                                                        If (hoff And 1) = 0 Then
                                                            dest = (dest And &HF&) Or ((collNum And &HF&) * 16)
                                                        Else
                                                            dest = (dest And &HF0&) Or (collNum And &HF&)
                                                        End If
                                                        gRam(addr) = CByte(dest)
                                                        sCyclesUsed = sCyclesUsed + 6
                                                    End If
                                                End If
                                                onscreen = True
                                                everonscreen = 1
                                            Else
                                                If onscreen Then Exit For
                                            End If
                                            hoff = hoff + hsign
                                        Next hloop
                                    ElseIf sprType = SPRITE_BOUNDARY Then
                                        For hloop = 0 To pixelWidth - 1
                                            If hoff >= 0 And hoff < HANDY_SCREEN_WIDTH Then
                                                If pixel <> 0 And pixel <> &HF& Then
                                                    addr = (lineBase + (hoff \ 2)) And &HFFFF&
                                                    dest = gRam(addr)
                                                    If (hoff And 1) = 0 Then
                                                        dest = (dest And &HF&) Or ((pixel And &HF&) * 16)
                                                    Else
                                                        dest = (dest And &HF0&) Or (pixel And &HF&)
                                                    End If
                                                    gRam(addr) = CByte(dest)
                                                    sCyclesUsed = sCyclesUsed + 6
                                                End If
                                                If pixel <> 0 Then
                                                    If collEnabled Then
                                                        addr = (lineCollBase + (hoff \ 2)) And &HFFFF&
                                                        dest = gRam(addr)
                                                        If (hoff And 1) = 0 Then coll = ShrU(dest, 4) And &HF& Else coll = dest And &HF&
                                                        sCyclesUsed = sCyclesUsed + 3
                                                        If coll > sCollision Then sCollision = coll
                                                        If (hoff And 1) = 0 Then
                                                            dest = (dest And &HF&) Or ((collNum And &HF&) * 16)
                                                        Else
                                                            dest = (dest And &HF0&) Or (collNum And &HF&)
                                                        End If
                                                        gRam(addr) = CByte(dest)
                                                        sCyclesUsed = sCyclesUsed + 6
                                                    End If
                                                End If
                                                onscreen = True
                                                everonscreen = 1
                                            Else
                                                If onscreen Then Exit For
                                            End If
                                            hoff = hoff + hsign
                                        Next hloop
                                    ElseIf sprType = SPRITE_SHADOW Then
                                        For hloop = 0 To pixelWidth - 1
                                            If hoff >= 0 And hoff < HANDY_SCREEN_WIDTH Then
                                                If pixel <> 0 Then
                                                    addr = (lineBase + (hoff \ 2)) And &HFFFF&
                                                    dest = gRam(addr)
                                                    If (hoff And 1) = 0 Then
                                                        dest = (dest And &HF&) Or ((pixel And &HF&) * 16)
                                                    Else
                                                        dest = (dest And &HF0&) Or (pixel And &HF&)
                                                    End If
                                                    gRam(addr) = CByte(dest)
                                                    sCyclesUsed = sCyclesUsed + 6
                                                End If
                                                If pixel <> 0 And pixel <> &HE& Then
                                                    If collEnabled Then
                                                        addr = (lineCollBase + (hoff \ 2)) And &HFFFF&
                                                        dest = gRam(addr)
                                                        If (hoff And 1) = 0 Then coll = ShrU(dest, 4) And &HF& Else coll = dest And &HF&
                                                        sCyclesUsed = sCyclesUsed + 3
                                                        If coll > sCollision Then sCollision = coll
                                                        If (hoff And 1) = 0 Then
                                                            dest = (dest And &HF&) Or ((collNum And &HF&) * 16)
                                                        Else
                                                            dest = (dest And &HF0&) Or (collNum And &HF&)
                                                        End If
                                                        gRam(addr) = CByte(dest)
                                                        sCyclesUsed = sCyclesUsed + 6
                                                    End If
                                                End If
                                                onscreen = True
                                                everonscreen = 1
                                            Else
                                                If onscreen Then Exit For
                                            End If
                                            hoff = hoff + hsign
                                        Next hloop
                                    ElseIf sprType = SPRITE_XOR_SHADOW Then
                                        For hloop = 0 To pixelWidth - 1
                                            If hoff >= 0 And hoff < HANDY_SCREEN_WIDTH Then
                                                If pixel <> 0 Then
                                                    addr = (lineBase + (hoff \ 2)) And &HFFFF&
                                                    dest = gRam(addr)
                                                    If (hoff And 1) = 0 Then
                                                        dest = (dest And &HF&) Or ((((ShrU(dest, 4) And &HF&) Xor pixel) And &HF&) * 16)
                                                    Else
                                                        dest = (dest And &HF0&) Or ((dest And &HF&) Xor pixel)
                                                    End If
                                                    gRam(addr) = CByte(dest)
                                                    sCyclesUsed = sCyclesUsed + 9
                                                End If
                                                If pixel <> 0 And pixel <> &HE& Then
                                                    If collEnabled Then
                                                        addr = (lineCollBase + (hoff \ 2)) And &HFFFF&
                                                        dest = gRam(addr)
                                                        If (hoff And 1) = 0 Then coll = ShrU(dest, 4) And &HF& Else coll = dest And &HF&
                                                        sCyclesUsed = sCyclesUsed + 3
                                                        If coll > sCollision Then sCollision = coll
                                                        If (hoff And 1) = 0 Then
                                                            dest = (dest And &HF&) Or ((collNum And &HF&) * 16)
                                                        Else
                                                            dest = (dest And &HF0&) Or (collNum And &HF&)
                                                        End If
                                                        gRam(addr) = CByte(dest)
                                                        sCyclesUsed = sCyclesUsed + 6
                                                    End If
                                                End If
                                                onscreen = True
                                                everonscreen = 1
                                            Else
                                                If onscreen Then Exit For
                                            End If
                                            hoff = hoff + hsign
                                        Next hloop
                                    End If
                                Loop
                            End If
                            voff = voff + vsign
                            If enableStretch Then
                                sReg(SR_SPRHSIZ) = (sReg(SR_SPRHSIZ) + sReg(SR_STRETCH)) And &HFFFF&
                            End If
                            If enableTilt Then
                                sReg(SR_TILTACUM) = (sReg(SR_TILTACUM) + sReg(SR_TILT)) And &HFFFF&
                            End If
                        Next vloop
                        If sSprSysVStretch <> 0 Then
                            sReg(SR_SPRVSIZ) = (sReg(SR_SPRVSIZ) + sReg(SR_STRETCH) * pixelHeight) And &HFFFF&
                        End If
                        sReg(SR_SPRDLINE) = (sReg(SR_SPRDLINE) + sReg(SR_SPRDOFF)) And &HFFFF&
                    Loop
                Else
                    Do
                        doff = Suzy_LineInit(0)
                        sReg(SR_SPRDOFF) = doff
                        sReg(SR_SPRDLINE) = (sReg(SR_SPRDLINE) + doff) And &HFFFF&
                        If doff = 1 Then Exit Do
                        If doff = 0 Then
                            loopQ = 4
                            Exit Do
                        End If
                    Loop
                End If
                quadrant = (quadrant + 1) And 3
            Next loopQ
            If sSprCollCollide = 0 And sSprSysNoCollide = 0 Then
                Select Case sSprCtl0Type
                    Case SPRITE_XOR_SHADOW, SPRITE_BOUNDARY, SPRITE_NORMAL, SPRITE_BOUNDARY_SHADOW, SPRITE_SHADOW
                        coldep = (sReg(SR_SCBADR) + sReg(SR_COLLOFF)) And &HFFFF&
                        Bus_PokeRAM coldep, (sCollision And &HF&)
                    Case Else
                End Select
            End If
            If sEverOn <> 0 Then
                coldep = (sReg(SR_SCBADR) + sReg(SR_COLLOFF)) And &HFFFF&
                coldat = Bus_PeekRAM(coldep)
                If everonscreen = 0 Then
                    coldat = coldat Or &H80&
                Else
                    coldat = coldat And &H7F&
                End If
                Bus_PokeRAM coldep, coldat
            End If
        End If
        sprcount = sprcount + 1
        If sprcount > 4096 Then
            gSystemHalt = True
            Suzy_PaintSprites = 0
#If EMU_DEBUG Then
            gProfSuzy = gProfSuzy + (ProfNow() - tProf0)
#End If
            Exit Function
        End If
    Loop
    Suzy_PaintSprites = sCyclesUsed
#If EMU_DEBUG Then
    gProfSuzy = gProfSuzy + (ProfNow() - tProf0)
#End If
End Function

'================================================
' Suzy_Poke
'================================================
Public Sub Suzy_Poke(ByVal addr As Long, ByVal value As Long)
    Suzy_PokeInternal addr And &HFF&, value And &HFF&
End Sub

'================================================
' Suzy_PokeInternal
'================================================
Private Sub Suzy_PokeInternal(ByVal r As Long, ByVal data As Long)
    Dim idx   As Long
    Dim audin As Boolean
    If r <= &H2F& Then
        idx = r \ 2
        If (r And 1) = 0 Then
            If idx = SR_VSIZACUM Then
                sReg(SR_VSIZACUM) = data
            Else
                sReg(idx) = data
            End If
        Else
            sReg(idx) = (sReg(idx) And &HFF&) Or (data * &H100&)
        End If
        Exit Sub
    End If
    Select Case r
        Case SR_MATHD, SR_MATHC, SR_MATHB, SR_MATHA, SR_MATHP, SR_MATHN, SR_MATHH, SR_MATHG, SR_MATHF, SR_MATHE, SR_MATHM, SR_MATHL, SR_MATHK, SR_MATHJ
            Suzy_MathWriteByte r, data
        Case SR_SPRCTL0
            sSprCtl0Type = data And 7
            sSprCtl0VFlip = data And &H10&
            sSprCtl0HFlip = data And &H20&
            sSprCtl0PixelBits = (ShrU(data, 6) And 3) + 1
        Case SR_SPRCTL1
            sSprCtl1StartLeft = data And 1
            sSprCtl1StartUp = data And 2
            sSprCtl1SkipSprite = data And 4
            sSprCtl1ReloadPalette = data And 8
            sSprCtl1ReloadDepth = ShrU(data, 4) And 3
            sSprCtl1Sizing = data And &H40&
            sSprCtl1Literal = data And &H80&
        Case SR_SPRCOLL
            sSprCollNumber = data And &HF&
            sSprCollCollide = data And &H20&
        Case SR_SPRINIT
            sSprInit = data
        Case SR_SUZYBUSEN
            sSuzyBusEn = data And 1
        Case SR_SPRGO
            sSprGo = data And 1
            sEverOn = data And 4
        Case SR_SPRSYS
            sSprSysStopOnCurrent = data And 2
            If (data And 4) <> 0 Then sSprSysUnsafeAccess = 0
            sSprSysLeftHand = data And 8
            sSprSysVStretch = data And &H10&
            sSprSysNoCollide = data And &H20&
            sSprSysAccumulate = data And &H40&
            sSprSysSignedMath = data And &H80&
        Case SR_RCART0
            audin = gCartAudin And Mikie_AudInValue()
            If audin Then
                Cart_Poke0A data
            Else
                Cart_Poke0 data
            End If
            Eeprom_ProcessCounter gCartCounter
        Case SR_RCART1
            audin = gCartAudin And Mikie_AudInValue()
            If audin Then
                Cart_Poke1A data
            Else
                Cart_Poke1 data
            End If
            Eeprom_ProcessCounter gCartCounter
        Case SR_LEDS, SR_PPPORTSTAT, SR_PPPORTDATA, SR_HOWIE
        Case SR_SUZYHREV, SR_JOYSTICK, SR_SWITCHES
        Case Else
    End Select
End Sub

'================================================
' Suzy_Peek
'================================================
Public Function Suzy_Peek(ByVal addr As Long) As Long
    Dim r      As Long
    Dim idx    As Long
    Dim retval As Long
    r = addr And &HFF&
    If r <= &H2F& Then
        idx = r \ 2
        If (r And 1) = 0 Then
            Suzy_Peek = sReg(idx) And &HFF&
        Else
            Suzy_Peek = ShrU(sReg(idx), 8) And &HFF&
        End If
        Exit Function
    End If
    Select Case r
        Case SR_MATHD, SR_MATHC, SR_MATHB, SR_MATHA, SR_MATHP, SR_MATHN, SR_MATHH, SR_MATHG, SR_MATHF, SR_MATHE, SR_MATHM, SR_MATHL, SR_MATHK, SR_MATHJ
            Suzy_Peek = Suzy_MathReadByte(r)
        Case SR_SUZYHREV
            Suzy_Peek = 1
        Case SR_SPRSYS
            retval = 0
            If gSystemCPUSleep Then retval = retval Or 1
            If sSprSysStopOnCurrent <> 0 Then retval = retval Or 2
            If sSprSysUnsafeAccess <> 0 Then retval = retval Or 4
            If sSprSysLeftHand <> 0 Then retval = retval Or 8
            If sSprSysVStretch <> 0 Then retval = retval Or &H10&
            If sSprSysLastCarry <> 0 Then retval = retval Or &H20&
            If sSprSysMathbit <> 0 Then retval = retval Or &H40&
            If sSprSysMathInProgress <> 0 Then retval = retval Or &H80&
            Suzy_Peek = retval
        Case SR_JOYSTICK
#If EMU_DEBUG Then
            gDbgJoyReads = gDbgJoyReads + 1
            If sJoystick <> 0 Then gDbgJoyNonZero = gDbgJoyNonZero + 1
#End If
            If sSprSysLeftHand <> 0 Then
                Suzy_Peek = sJoystick
#If EMU_DEBUG Then
                gDbgJoyLast = Suzy_Peek
#End If
            Else
                retval = sJoystick
                Dim b As Long
                b = sJoystick
                retval = (b And &HCF&) Or ((b And &H10&) * 2) Or ((b And &H20&) \ 2)
                b = retval
                retval = (b And &H3F&) Or ((b And &H40&) * 2) Or ((b And &H80&) \ 2)
                Suzy_Peek = retval
#If EMU_DEBUG Then
                gDbgJoyLast = retval
#End If
            End If
        Case SR_SWITCHES
            Suzy_Peek = sSwitches
        Case SR_RCART0
            If gCartAudin And Mikie_AudInValue() Then
                retval = Cart_Peek0A()
            Else
                retval = Cart_Peek0()
            End If
            Eeprom_ProcessCounter gCartCounter
            Suzy_Peek = retval
        Case SR_RCART1
            If gCartAudin And Mikie_AudInValue() Then
                retval = Cart_Peek1A()
            Else
                retval = Cart_Peek1()
            End If
            Eeprom_ProcessCounter gCartCounter
            Suzy_Peek = retval
        Case SR_LEDS, SR_PPPORTSTAT, SR_PPPORTDATA, SR_HOWIE
            Suzy_Peek = &HFF&
        Case SR_SPRCTL0, SR_SPRCTL1, SR_SPRCOLL, SR_SPRINIT, SR_SUZYBUSEN, SR_SPRGO
            Suzy_Peek = &HFF&
        Case Else
            Suzy_Peek = &HFF&
    End Select
End Function

'================================================
' Suzy_StatePut
'================================================
Public Sub Suzy_StatePut(ByVal f As Long)
    Dim i As Long
    For i = 0 To 23
        Put #f, , sReg(i)
    Next i
    For i = 0 To 15
        Put #f, , sPenIndex(i)
    Next i
    Put #f, , sHSizAcum
    Put #f, , sCyclesUsed
    Put #f, , sMathABCD
    Put #f, , sMathEFGH
    Put #f, , sMathJKLM
    Put #f, , sMathNP
    Put #f, , sMathABSign
    Put #f, , sMathCDSign
    Put #f, , sMathEFGHSign
    Put #f, , sSprSysMathbit
    Put #f, , sSprSysMathInProgress
    Put #f, , sSprCtl0Type
    Put #f, , sSprCtl0VFlip
    Put #f, , sSprCtl0HFlip
    Put #f, , sSprCtl0PixelBits
    Put #f, , sSprCtl1StartLeft
    Put #f, , sSprCtl1StartUp
    Put #f, , sSprCtl1SkipSprite
    Put #f, , sSprCtl1ReloadPalette
    Put #f, , sSprCtl1ReloadDepth
    Put #f, , sSprCtl1Sizing
    Put #f, , sSprCtl1Literal
    Put #f, , sSprCollNumber
    Put #f, , sSprCollCollide
    Put #f, , sSprSysStopOnCurrent
    Put #f, , sSprSysLeftHand
    Put #f, , sSprSysVStretch
    Put #f, , sSprSysNoCollide
    Put #f, , sSprSysAccumulate
    Put #f, , sSprSysSignedMath
    Put #f, , sSprSysStatus
    Put #f, , sSprSysUnsafeAccess
    Put #f, , sSprSysLastCarry
    Put #f, , sSuzyBusEn
    Put #f, , sSprInit
    Put #f, , sSprGo
    Put #f, , sEverOn
    Put #f, , sLineType
    Put #f, , sLineShiftRegCount
    Put #f, , sLineShiftReg
    Put #f, , sLineRepeatCount
    Put #f, , sLinePixel
    Put #f, , sLinePacketBitsLeft
    Put #f, , sCollision
    Put #f, , sLineBaseAddress
    Put #f, , sLineCollisionAddress
    Put #f, , sJoystick
    Put #f, , sSwitches
End Sub

'================================================
' Suzy_StateGet
'================================================
Public Function Suzy_StateGet(ByVal f As Long) As Boolean
    Dim i As Long
    For i = 0 To 23
        Get #f, , sReg(i)
    Next i
    For i = 0 To 15
        Get #f, , sPenIndex(i)
    Next i
    Get #f, , sHSizAcum
    Get #f, , sCyclesUsed
    Get #f, , sMathABCD
    Get #f, , sMathEFGH
    Get #f, , sMathJKLM
    Get #f, , sMathNP
    Get #f, , sMathABSign
    Get #f, , sMathCDSign
    Get #f, , sMathEFGHSign
    Get #f, , sSprSysMathbit
    Get #f, , sSprSysMathInProgress
    Get #f, , sSprCtl0Type
    Get #f, , sSprCtl0VFlip
    Get #f, , sSprCtl0HFlip
    Get #f, , sSprCtl0PixelBits
    Get #f, , sSprCtl1StartLeft
    Get #f, , sSprCtl1StartUp
    Get #f, , sSprCtl1SkipSprite
    Get #f, , sSprCtl1ReloadPalette
    Get #f, , sSprCtl1ReloadDepth
    Get #f, , sSprCtl1Sizing
    Get #f, , sSprCtl1Literal
    Get #f, , sSprCollNumber
    Get #f, , sSprCollCollide
    Get #f, , sSprSysStopOnCurrent
    Get #f, , sSprSysLeftHand
    Get #f, , sSprSysVStretch
    Get #f, , sSprSysNoCollide
    Get #f, , sSprSysAccumulate
    Get #f, , sSprSysSignedMath
    Get #f, , sSprSysStatus
    Get #f, , sSprSysUnsafeAccess
    Get #f, , sSprSysLastCarry
    Get #f, , sSuzyBusEn
    Get #f, , sSprInit
    Get #f, , sSprGo
    Get #f, , sEverOn
    Get #f, , sLineType
    Get #f, , sLineShiftRegCount
    Get #f, , sLineShiftReg
    Get #f, , sLineRepeatCount
    Get #f, , sLinePixel
    Get #f, , sLinePacketBitsLeft
    Get #f, , sCollision
    Get #f, , sLineBaseAddress
    Get #f, , sLineCollisionAddress
    Get #f, , sJoystick
    Get #f, , sSwitches
    Suzy_StateGet = True
End Function
