Attribute VB_Name = "modLnxCpu"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxCpu
' Purpose: Cycle-stepped 65C02 core.
' Modeled on the Handy 65C02 core (zlib licence, Copyright (c) 2004 K. Wilkins).
' Addressing and operation helpers are called from the generated opcode table.
' ============================================================================

Public mPageStreamOpenOp(0 To 255) As Byte
Public mRefreshAccum               As Double
Public Cpu_PageModeEnabled         As Boolean
Public mStreamOpen                 As Boolean
Public mPageDiscounts              As Long
Public mBranchTaken                As Boolean
Private Cpu_PageCrossOp(0 To 255)  As Byte

'================================================
' Cpu_Init
'================================================
Public Sub Cpu_Init()
    Dim t As Long
    For t = 0 To 255
        Cpu_BCD0(t) = ((t \ 16) * 10) + (t And &HF&)
        Cpu_BCD1(t) = (((t Mod 100) \ 10) * 16) Or (t Mod 10)
    Next t
    Cpu_PageCrossOp(&H1D) = 1: Cpu_PageCrossOp(&H1E) = 1
    Cpu_PageCrossOp(&H3C) = 1: Cpu_PageCrossOp(&H3D) = 1: Cpu_PageCrossOp(&H3E) = 1
    Cpu_PageCrossOp(&H5D) = 1: Cpu_PageCrossOp(&H5E) = 1
    Cpu_PageCrossOp(&H7D) = 1: Cpu_PageCrossOp(&H7E) = 1
    Cpu_PageCrossOp(&HBC) = 1: Cpu_PageCrossOp(&HBD) = 1
    Cpu_PageCrossOp(&HDD) = 1: Cpu_PageCrossOp(&HFD) = 1
    Cpu_PageCrossOp(&H19) = 1: Cpu_PageCrossOp(&H39) = 1
    Cpu_PageCrossOp(&H59) = 1: Cpu_PageCrossOp(&H79) = 1
    Cpu_PageCrossOp(&HB9) = 1: Cpu_PageCrossOp(&HBE) = 1
    Cpu_PageCrossOp(&HD9) = 1: Cpu_PageCrossOp(&HF9) = 1
    Cpu_PageCrossOp(&H11) = 1: Cpu_PageCrossOp(&H31) = 1
    Cpu_PageCrossOp(&H51) = 1: Cpu_PageCrossOp(&H71) = 1
    Cpu_PageCrossOp(&HB1) = 1: Cpu_PageCrossOp(&HD1) = 1: Cpu_PageCrossOp(&HF1) = 1
    Dim op As Variant
    For Each op In Array(&H3, &H9, &HA, &HB, &H13, &H18, &H1A, &H1B, &H23, &H29, &H2A, &H2B, &H33, &H38, &H3A, &H3B, &H43, &H49, &H4A, &H4B, &H4C, &H53, &H58, &H5B, &H63, &H69, &H6A, &H6B, &H73, &H78, &H7B, &H83, &H88, &H89, &H8A, &H8B, &H93, &H98, &H9A, &H9B, &HA0, &HA2, &HA3, &HA8, &HA9, &HAA, &HAB, &HB3, &HB8, &HBA, &HBB, &HC0, &HC3, &HC8, &HC9, &HCA, &HCB, &HD3, &HD8, &HDB, &HE0, &HE3, &HE8, &HE9, &HEA, &HEB, &HF3, &HF8, &HFB, &H10, &H30, &H50, &H70, &H80, &H90, &HB0, &HD0, &HF0)
        mPageStreamOpenOp(CLng(op)) = 1
    Next op
    Cpu_Reset
End Sub

'================================================
' Cpu_Reset
'================================================
Public Sub Cpu_Reset()
    gCpuResetSeq = gCpuResetSeq + 1
    mRefreshAccum = 0#
    Cpu_PageModeEnabled = False
    mStreamOpen = False
    mPageDiscounts = 0
    Cpu_A = 0
    Cpu_X = 0
    Cpu_Y = 0
    Cpu_SP = &HFF&
    Cpu_Opcode = 0
    Cpu_Operand = 0
    Cpu_PC = Cpu_PeekW(BOOT_VECTOR)
    Cpu_N = 0
    Cpu_V = 0
    Cpu_B = 0
    Cpu_D = 0
    Cpu_I = 1
    Cpu_Z = 1
    Cpu_C = 0
    Cpu_IRQActive = 0
    gSystemNMI = False
    gSystemIRQ = False
    gSystemCPUSleep = False
    gSystemCPUSleep_Saved = False
End Sub

'================================================
' Cpu_PS
'================================================
Public Function Cpu_PS() As Long
    Dim ps As Long
    ps = &H20&
    If Cpu_N <> 0 Then ps = ps Or &H80&
    If Cpu_V <> 0 Then ps = ps Or &H40&
    If Cpu_B <> 0 Then ps = ps Or &H10&
    If Cpu_D <> 0 Then ps = ps Or &H8&
    If Cpu_I <> 0 Then ps = ps Or &H4&
    If Cpu_Z <> 0 Then ps = ps Or &H2&
    If Cpu_C <> 0 Then ps = ps Or &H1&
    Cpu_PS = ps
End Function

'================================================
' Cpu_SetPS
'================================================
Public Sub Cpu_SetPS(ByVal ps As Long)
    Cpu_N = ps And &H80&
    Cpu_V = ps And &H40&
    Cpu_B = 0
    Cpu_D = ps And &H8&
    Cpu_I = ps And &H4&
    Cpu_Z = ps And &H2&
    Cpu_C = ps And &H1&
End Sub

'================================================
' Cpu_PeekW
'================================================
Public Function Cpu_PeekW(ByVal addr As Long) As Long
    Dim lo As Long
    Dim hi As Long
    addr = addr And &HFFFF&
    If (Not gTestMode) And addr < &HFBFF& Then
        Cpu_PeekW = CLng(gRam(addr)) Or (CLng(gRam(addr + 1)) * &H100&)
        Exit Function
    End If
    lo = Bus_PeekCPU(addr)
    hi = Bus_PeekCPU((addr + 1) And &HFFFF&)
    Cpu_PeekW = (lo And &HFF&) Or ((hi And &HFF&) * &H100&)
End Function

'================================================
' Cpu_Push
'================================================
Private Sub Cpu_Push(ByVal value As Long)
    Dim addr As Long
    addr = &H100& + (Cpu_SP And &HFF&)
    If Not gTestMode Then
        gRam(addr) = CByte(value And &HFF&)
    Else
        Bus_PokeCPU addr, value And &HFF&
    End If
    Cpu_SP = (Cpu_SP - 1) And &HFF&
End Sub

'================================================
' Cpu_Pull
'================================================
Private Function Cpu_Pull() As Long
    Dim addr As Long
    Cpu_SP = (Cpu_SP + 1) And &HFF&
    addr = &H100& + (Cpu_SP And &HFF&)
    If Not gTestMode Then
        Cpu_Pull = gRam(addr)
    Else
        Cpu_Pull = Bus_PeekCPU(addr)
    End If
End Function

'================================================
' Cpu_Update
'================================================
Public Sub Cpu_Update()
    Dim cycleBefore As Double
    cycleBefore = gSystemCycleCount
    If gSystemIRQ And (Cpu_I = 0) Then
        Cpu_Push ShrU(Cpu_PC, 8)
        Cpu_Push Cpu_PC And &HFF&
        Cpu_Push Cpu_PS() And &HEF&
        Cpu_I = 1
        Cpu_D = 0
        Cpu_PC = Cpu_PeekW(IRQ_VECTOR)
        gSystemCPUSleep_Saved = gSystemCPUSleep
        gSystemCPUSleep = False
        gSystemCycleCount = gSystemCycleCount + (7 * CPU_RDWR_CYC)
        gIRQEntryCycle = gSystemCycleCount
        gSystemIRQ = False
        mStreamOpen = False
    End If
    If gSystemCPUSleep Then Exit Sub
    If gSystemHalt Then Exit Sub
    mPageDiscounts = 0
    mBranchTaken = False
    If Cpu_PageModeEnabled And mStreamOpen And ((Cpu_PC And &HF&) <> 0) Then mPageDiscounts = 1
    If (Not gTestMode) And Cpu_PC < &HFC00& Then
        Cpu_Opcode = gRam(Cpu_PC)
    Else
        Cpu_Opcode = Bus_PeekCPU(Cpu_PC)
    End If
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
    Cpu_ExecuteOpcode
    Cpu_PC = Cpu_PC And &HFFFF&
    If mPageDiscounts <> 0 Then gSystemCycleCount = gSystemCycleCount - mPageDiscounts
    If mPageStreamOpenOp(Cpu_Opcode) <> 0 And Not mBranchTaken Then
        mStreamOpen = True
    Else
        mStreamOpen = False
    End If
    Dim dmaStall As Long
    If mLcdDmaBurstsLeft > 0 Then
        If gSystemCycleCount >= mLcdDmaNextCycle Then dmaStall = Mikie_PollLcdDmaStall()
    End If
    If dmaStall <> 0 Then gSystemCycleCount = gSystemCycleCount + dmaStall
    mRefreshAccum = mRefreshAccum + (gSystemCycleCount - cycleBefore)
    Do While mRefreshAccum >= 256#
        gSystemCycleCount = gSystemCycleCount + 4#
        mRefreshAccum = mRefreshAccum - 256#
    Loop
End Sub

'================================================
' Cpu_xIMMEDIATE
'================================================
Public Sub Cpu_xIMMEDIATE()
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    Cpu_Operand = Cpu_PC
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
End Sub

'================================================
' Cpu_xABSOLUTE
'================================================
Public Sub Cpu_xABSOLUTE()
    Dim lo As Long
    Dim hi As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
        If ((Cpu_PC + 1) And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFBFF& Then
        Cpu_Operand = CLng(gRam(Cpu_PC)) Or (CLng(gRam(Cpu_PC + 1)) * &H100&)
    Else
        lo = Bus_PeekCPU(Cpu_PC)
        hi = Bus_PeekCPU((Cpu_PC + 1) And &HFFFF&)
        Cpu_Operand = (lo And &HFF&) Or ((hi And &HFF&) * &H100&)
    End If
    Cpu_PC = (Cpu_PC + 2) And &HFFFF&
End Sub

'================================================
' Cpu_xZEROPAGE
'================================================
Public Sub Cpu_xZEROPAGE()
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFC00& Then
        Cpu_Operand = gRam(Cpu_PC)
    Else
        Cpu_Operand = Bus_PeekCPU(Cpu_PC)
    End If
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
End Sub

'================================================
' Cpu_xZEROPAGE_X
'================================================
Public Sub Cpu_xZEROPAGE_X()
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFC00& Then
        Cpu_Operand = (CLng(gRam(Cpu_PC)) + Cpu_X) And &HFF&
    Else
        Cpu_Operand = (Bus_PeekCPU(Cpu_PC) + Cpu_X) And &HFF&
    End If
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
End Sub

'================================================
' Cpu_xZEROPAGE_Y
'================================================
Public Sub Cpu_xZEROPAGE_Y()
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFC00& Then
        Cpu_Operand = (CLng(gRam(Cpu_PC)) + Cpu_Y) And &HFF&
    Else
        Cpu_Operand = (Bus_PeekCPU(Cpu_PC) + Cpu_Y) And &HFF&
    End If
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
End Sub

'================================================
' Cpu_xABSOLUTE_X
'================================================
Public Sub Cpu_xABSOLUTE_X()
    Dim base As Long
    Dim lo   As Long
    Dim hi   As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
        If ((Cpu_PC + 1) And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFBFF& Then
        base = CLng(gRam(Cpu_PC)) Or (CLng(gRam(Cpu_PC + 1)) * &H100&)
    Else
        lo = Bus_PeekCPU(Cpu_PC)
        hi = Bus_PeekCPU((Cpu_PC + 1) And &HFFFF&)
        base = (lo And &HFF&) Or ((hi And &HFF&) * &H100&)
    End If
    Cpu_Operand = (base + Cpu_X) And &HFFFF&
    Cpu_PC = (Cpu_PC + 2) And &HFFFF&
    If Cpu_PageCrossOp(Cpu_Opcode) <> 0 Then
        If ((base Xor Cpu_Operand) And &HFF00&) <> 0 Then
            gSystemCycleCount = gSystemCycleCount + CPU_RDWR_CYC
        End If
    End If
End Sub

'================================================
' Cpu_xABSOLUTE_Y
'================================================
Public Sub Cpu_xABSOLUTE_Y()
    Dim base As Long
    Dim lo   As Long
    Dim hi   As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
        If ((Cpu_PC + 1) And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFBFF& Then
        base = CLng(gRam(Cpu_PC)) Or (CLng(gRam(Cpu_PC + 1)) * &H100&)
    Else
        lo = Bus_PeekCPU(Cpu_PC)
        hi = Bus_PeekCPU((Cpu_PC + 1) And &HFFFF&)
        base = (lo And &HFF&) Or ((hi And &HFF&) * &H100&)
    End If
    Cpu_Operand = (base + Cpu_Y) And &HFFFF&
    Cpu_PC = (Cpu_PC + 2) And &HFFFF&
    If Cpu_PageCrossOp(Cpu_Opcode) <> 0 Then
        If ((base Xor Cpu_Operand) And &HFF00&) <> 0 Then
            gSystemCycleCount = gSystemCycleCount + CPU_RDWR_CYC
        End If
    End If
End Sub

'================================================
' Cpu_xINDIRECT_ABSOLUTE_X
'================================================
Public Sub Cpu_xINDIRECT_ABSOLUTE_X()
    Dim a As Long
    Dim w As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
        If ((Cpu_PC + 1) And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFBFF& Then
        w = CLng(gRam(Cpu_PC)) Or (CLng(gRam(Cpu_PC + 1)) * &H100&)
    Else
        w = Cpu_PeekW(Cpu_PC)
    End If
    a = (w + Cpu_X) And &HFFFF&
    Cpu_PC = (Cpu_PC + 2) And &HFFFF&
    Cpu_Operand = Cpu_PeekW(a)
End Sub

'================================================
' Cpu_xINDIRECT_X
'================================================
Public Sub Cpu_xINDIRECT_X()
    Dim zp As Long
    Dim lo As Long
    Dim hi As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFC00& Then
        zp = (CLng(gRam(Cpu_PC)) + Cpu_X) And &HFF&
    Else
        zp = (Bus_PeekCPU(Cpu_PC) + Cpu_X) And &HFF&
    End If
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
    If Not gTestMode Then
        Cpu_Operand = CLng(gRam(zp)) Or (CLng(gRam(zp + 1)) * &H100&)
    Else
        lo = Bus_PeekCPU(zp)
        hi = Bus_PeekCPU((zp + 1) And &HFFFF&)
        Cpu_Operand = (lo And &HFF&) Or ((hi And &HFF&) * &H100&)
    End If
End Sub

'================================================
' Cpu_xINDIRECT_Y
'================================================
Public Sub Cpu_xINDIRECT_Y()
    Dim a    As Long
    Dim base As Long
    Dim lo   As Long
    Dim hi   As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFC00& Then
        a = gRam(Cpu_PC)
    Else
        a = Bus_PeekCPU(Cpu_PC)
    End If
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
    If Not gTestMode Then
        base = CLng(gRam(a)) Or (CLng(gRam(a + 1)) * &H100&)
    Else
        lo = Bus_PeekCPU(a)
        hi = Bus_PeekCPU((a + 1) And &HFFFF&)
        base = (lo And &HFF&) Or ((hi And &HFF&) * &H100&)
    End If
    Cpu_Operand = (base + Cpu_Y) And &HFFFF&
    If Cpu_PageCrossOp(Cpu_Opcode) <> 0 Then
        If ((base Xor Cpu_Operand) And &HFF00&) <> 0 Then
            gSystemCycleCount = gSystemCycleCount + CPU_RDWR_CYC
        End If
    End If
End Sub

'================================================
' Cpu_xINDIRECT_ABSOLUTE
'================================================
Public Sub Cpu_xINDIRECT_ABSOLUTE()
    Dim a As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
        If ((Cpu_PC + 1) And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFBFF& Then
        a = CLng(gRam(Cpu_PC)) Or (CLng(gRam(Cpu_PC + 1)) * &H100&)
    Else
        a = Cpu_PeekW(Cpu_PC)
    End If
    Cpu_PC = (Cpu_PC + 2) And &HFFFF&
    Cpu_Operand = Cpu_PeekW(a)
End Sub

'================================================
' Cpu_xINDIRECT
'================================================
Public Sub Cpu_xINDIRECT()
    Dim a  As Long
    Dim lo As Long
    Dim hi As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If (Not gTestMode) And Cpu_PC < &HFC00& Then
        a = gRam(Cpu_PC)
    Else
        a = Bus_PeekCPU(Cpu_PC)
    End If
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
    If Not gTestMode Then
        Cpu_Operand = CLng(gRam(a)) Or (CLng(gRam(a + 1)) * &H100&)
    Else
        lo = Bus_PeekCPU(a)
        hi = Bus_PeekCPU((a + 1) And &HFFFF&)
        Cpu_Operand = (lo And &HFF&) Or ((hi And &HFF&) * &H100&)
    End If
End Sub

'================================================
' Cpu_xILLEGAL
'================================================
Public Sub Cpu_xILLEGAL()
End Sub

'================================================
' Cpu_xNOP
'================================================
Public Sub Cpu_xNOP()
End Sub

'================================================
' Cpu_xADC
'================================================
Public Sub Cpu_xADC()
    Dim value As Long
    Dim c     As Long
    Dim sum   As Long
    Dim lo    As Long
    Dim hi    As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    If Cpu_D <> 0 Then
        gSystemCycleCount = gSystemCycleCount + CPU_RDWR_CYC
        If Cpu_C <> 0 Then c = 1 Else c = 0
        lo = (Cpu_A And &HF&) + (value And &HF&) + c
        hi = (Cpu_A And &HF0&) + (value And &HF0&)
        Cpu_V = 0
        Cpu_C = 0
        If lo > 9 Then
            hi = hi + &H10&
            lo = lo + 6
        End If
        If ((Cpu_A Xor value) And &H80&) = 0 Then
            If ((Cpu_A Xor hi) And &H80&) <> 0 Then Cpu_V = 1
        End If
        If hi > &H90& Then hi = hi + &H60&
        If (hi And &HFF00&) <> 0 Then Cpu_C = 1
        Cpu_A = (lo And &HF&) + (hi And &HF0&)
    Else
        If Cpu_C <> 0 Then c = 1 Else c = 0
        sum = Cpu_A + value + c
        Cpu_V = 0
        Cpu_C = 0
        If ((Cpu_A Xor value) And &H80&) = 0 Then
            If ((Cpu_A Xor sum) And &H80&) <> 0 Then Cpu_V = 1
        End If
        If (sum And &HFF00&) <> 0 Then Cpu_C = 1
        Cpu_A = sum And &HFF&
    End If
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xSBC
'================================================
Public Sub Cpu_xSBC()
    Dim value As Long
    Dim c     As Long
    Dim sum   As Long
    Dim lo    As Long
    Dim hi    As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    If Cpu_D <> 0 Then
        gSystemCycleCount = gSystemCycleCount + CPU_RDWR_CYC
        If Cpu_C = 0 Then c = 1 Else c = 0
        sum = Cpu_A - value - c
        lo = (Cpu_A And &HF&) - (value And &HF&) - c
        hi = (Cpu_A And &HF0&) - (value And &HF0&)
        Cpu_V = 0
        Cpu_C = 0
        If ((Cpu_A Xor value) And (Cpu_A Xor sum) And &H80&) <> 0 Then Cpu_V = 1
        If (lo And &HF0&) <> 0 Then lo = lo - 6
        If (lo And &H80&) <> 0 Then hi = hi - &H10&
        If (hi And &HF00&) <> 0 Then hi = hi - &H60&
        If (sum And &HFF00&) = 0 Then Cpu_C = 1
        Cpu_A = (lo And &HF&) + (hi And &HF0&)
    Else
        If Cpu_C = 0 Then c = 1 Else c = 0
        sum = Cpu_A - value - c
        Cpu_V = 0
        Cpu_C = 0
        If ((Cpu_A Xor value) And (Cpu_A Xor sum) And &H80&) <> 0 Then Cpu_V = 1
        If (sum And &HFF00&) = 0 Then Cpu_C = 1
        Cpu_A = sum And &HFF&
    End If
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xAND
'================================================
Public Sub Cpu_xAND()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    Cpu_A = Cpu_A And value
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xORA
'================================================
Public Sub Cpu_xORA()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    Cpu_A = Cpu_A Or value
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xEOR
'================================================
Public Sub Cpu_xEOR()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    Cpu_A = Cpu_A Xor value
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xASL
'================================================
Public Sub Cpu_xASL()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    Cpu_C = value And &H80&
    value = (value * 2) And &HFF&
    If ((value) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (value) And &H80&
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((value) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (value) And &HFF&
    End If
End Sub

'================================================
' Cpu_xASLA
'================================================
Public Sub Cpu_xASLA()
    Cpu_C = Cpu_A And &H80&
    Cpu_A = (Cpu_A * 2) And &HFF&
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xLSR
'================================================
Public Sub Cpu_xLSR()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    Cpu_C = value And &H1&
    value = ShrU(value, 1) And &H7F&
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((value) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (value) And &HFF&
    End If
    If ((value) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (value) And &H80&
End Sub

'================================================
' Cpu_xLSRA
'================================================
Public Sub Cpu_xLSRA()
    Cpu_C = Cpu_A And &H1&
    Cpu_A = ShrU(Cpu_A, 1) And &H7F&
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xROL
'================================================
Public Sub Cpu_xROL()
    Dim value As Long
    Dim oldC  As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    oldC = Cpu_C
    Cpu_C = value And &H80&
    If oldC <> 0 Then
        value = ((value * 2) Or 1) And &HFF&
    Else
        value = (value * 2) And &HFF&
    End If
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((value) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (value) And &HFF&
    End If
    If ((value) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (value) And &H80&
End Sub

'================================================
' Cpu_xROLA
'================================================
Public Sub Cpu_xROLA()
    Dim oldC As Long
    oldC = Cpu_C
    Cpu_C = Cpu_A And &H80&
    If oldC <> 0 Then
        Cpu_A = ((Cpu_A * 2) Or 1) And &HFF&
    Else
        Cpu_A = (Cpu_A * 2) And &HFF&
    End If
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xROR
'================================================
Public Sub Cpu_xROR()
    Dim value As Long
    Dim oldC  As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    oldC = Cpu_C
    Cpu_C = value And &H1&
    value = ShrU(value, 1) And &H7F&
    If oldC <> 0 Then value = value Or &H80&
    value = value And &HFF&
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((value) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (value) And &HFF&
    End If
    If ((value) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (value) And &H80&
End Sub

'================================================
' Cpu_xRORA
'================================================
Public Sub Cpu_xRORA()
    Dim oldC As Long
    oldC = Cpu_C
    Cpu_C = Cpu_A And &H1&
    Cpu_A = ShrU(Cpu_A, 1) And &H7F&
    If oldC <> 0 Then Cpu_A = Cpu_A Or &H80&
    Cpu_A = Cpu_A And &HFF&
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xBIT
'================================================
Public Sub Cpu_xBIT()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    If (Cpu_A And value) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    If Cpu_Opcode <> &H89& Then
        Cpu_N = value And &H80&
        Cpu_V = value And &H40&
    End If
End Sub

'================================================
' Cpu_xCMP
'================================================
Public Sub Cpu_xCMP()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    If Cpu_A >= value Then
        Cpu_C = 1
    Else
        Cpu_C = 0
    End If
    If (((Cpu_A - value) And &HFF&) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = ((Cpu_A - value) And &HFF&) And &H80&
End Sub

'================================================
' Cpu_xCPX
'================================================
Public Sub Cpu_xCPX()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    If Cpu_X >= value Then
        Cpu_C = 1
    Else
        Cpu_C = 0
    End If
    If (((Cpu_X - value) And &HFF&) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = ((Cpu_X - value) And &HFF&) And &H80&
End Sub

'================================================
' Cpu_xCPY
'================================================
Public Sub Cpu_xCPY()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    If Cpu_Y >= value Then
        Cpu_C = 1
    Else
        Cpu_C = 0
    End If
    If (((Cpu_Y - value) And &HFF&) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = ((Cpu_Y - value) And &HFF&) And &H80&
End Sub

'================================================
' Cpu_xDEC
'================================================
Public Sub Cpu_xDEC()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    value = (value - 1) And &HFF&
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((value) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (value) And &HFF&
    End If
    If ((value) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (value) And &H80&
End Sub

'================================================
' Cpu_xDECA
'================================================
Public Sub Cpu_xDECA()
    Cpu_A = (Cpu_A - 1) And &HFF&
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xDEX
'================================================
Public Sub Cpu_xDEX()
    Cpu_X = (Cpu_X - 1) And &HFF&
    If ((Cpu_X) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_X) And &H80&
End Sub

'================================================
' Cpu_xDEY
'================================================
Public Sub Cpu_xDEY()
    Cpu_Y = (Cpu_Y - 1) And &HFF&
    If ((Cpu_Y) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_Y) And &H80&
End Sub

'================================================
' Cpu_xINC
'================================================
Public Sub Cpu_xINC()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    value = (value + 1) And &HFF&
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((value) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (value) And &HFF&
    End If
    If ((value) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (value) And &H80&
End Sub

'================================================
' Cpu_xINCA
'================================================
Public Sub Cpu_xINCA()
    Cpu_A = (Cpu_A + 1) And &HFF&
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xINX
'================================================
Public Sub Cpu_xINX()
    Cpu_X = (Cpu_X + 1) And &HFF&
    If ((Cpu_X) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_X) And &H80&
End Sub

'================================================
' Cpu_xINY
'================================================
Public Sub Cpu_xINY()
    Cpu_Y = (Cpu_Y + 1) And &HFF&
    If ((Cpu_Y) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_Y) And &H80&
End Sub

'================================================
' Cpu_xLDA
'================================================
Public Sub Cpu_xLDA()
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        Cpu_A = gRam(Cpu_Operand)
    Else
        Cpu_A = Bus_PeekCPU(Cpu_Operand) And &HFF&
    End If
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xLDX
'================================================
Public Sub Cpu_xLDX()
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        Cpu_X = gRam(Cpu_Operand)
    Else
        Cpu_X = Bus_PeekCPU(Cpu_Operand) And &HFF&
    End If
    If ((Cpu_X) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_X) And &H80&
End Sub

'================================================
' Cpu_xLDY
'================================================
Public Sub Cpu_xLDY()
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        Cpu_Y = gRam(Cpu_Operand)
    Else
        Cpu_Y = Bus_PeekCPU(Cpu_Operand) And &HFF&
    End If
    If ((Cpu_Y) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_Y) And &H80&
End Sub

'================================================
' Cpu_xSTA
'================================================
Public Sub Cpu_xSTA()
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((Cpu_A) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (Cpu_A) And &HFF&
    End If
End Sub

'================================================
' Cpu_xSTX
'================================================
Public Sub Cpu_xSTX()
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((Cpu_X) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (Cpu_X) And &HFF&
    End If
End Sub

'================================================
' Cpu_xSTY
'================================================
Public Sub Cpu_xSTY()
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((Cpu_Y) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (Cpu_Y) And &HFF&
    End If
End Sub

'================================================
' Cpu_xSTZ
'================================================
Public Sub Cpu_xSTZ()
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((0) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (0) And &HFF&
    End If
End Sub

'================================================
' Cpu_xJMP
'================================================
Public Sub Cpu_xJMP()
    Cpu_PC = Cpu_Operand And &HFFFF&
End Sub

'================================================
' Cpu_xJSR
'================================================
Public Sub Cpu_xJSR()
    Cpu_Push ShrU((Cpu_PC - 1) And &HFFFF&, 8)
    Cpu_Push (Cpu_PC - 1) And &HFF&
    Cpu_PC = Cpu_Operand And &HFFFF&
End Sub

'================================================
' Cpu_xPHA
'================================================
Public Sub Cpu_xPHA()
    Cpu_Push Cpu_A
End Sub

'================================================
' Cpu_xPHP
'================================================
Public Sub Cpu_xPHP()
    Cpu_Push Cpu_PS() Or &H10&
End Sub

'================================================
' Cpu_xPHX
'================================================
Public Sub Cpu_xPHX()
    Cpu_Push Cpu_X
End Sub

'================================================
' Cpu_xPHY
'================================================
Public Sub Cpu_xPHY()
    Cpu_Push Cpu_Y
End Sub

'================================================
' Cpu_xPLA
'================================================
Public Sub Cpu_xPLA()
    Cpu_A = Cpu_Pull() And &HFF&
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xPLP
'================================================
Public Sub Cpu_xPLP()
    Cpu_SetPS Cpu_Pull()
End Sub

'================================================
' Cpu_xPLX
'================================================
Public Sub Cpu_xPLX()
    Cpu_X = Cpu_Pull() And &HFF&
    If ((Cpu_X) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_X) And &H80&
End Sub

'================================================
' Cpu_xPLY
'================================================
Public Sub Cpu_xPLY()
    Cpu_Y = Cpu_Pull() And &HFF&
    If ((Cpu_Y) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_Y) And &H80&
End Sub

'================================================
' Cpu_xBRK
'================================================
Public Sub Cpu_xBRK()
    Cpu_PC = (Cpu_PC + 1) And &HFFFF&
    Cpu_Push ShrU(Cpu_PC, 8)
    Cpu_Push Cpu_PC And &HFF&
    Cpu_Push Cpu_PS() Or &H10&
    Cpu_D = 0
    Cpu_I = 1
    Cpu_PC = Cpu_PeekW(IRQ_VECTOR)
End Sub

'================================================
' Cpu_xRTI
'================================================
Public Sub Cpu_xRTI()
    Dim lo As Long
    Dim hi As Long
    Cpu_SetPS Cpu_Pull()
    lo = Cpu_Pull() And &HFF&
    hi = Cpu_Pull() And &HFF&
    Cpu_PC = lo Or (hi * &H100&)
End Sub

'================================================
' Cpu_xRTS
'================================================
Public Sub Cpu_xRTS()
    Dim lo As Long
    Dim hi As Long
    lo = Cpu_Pull() And &HFF&
    hi = Cpu_Pull() And &HFF&
    Cpu_PC = ((lo Or (hi * &H100&)) + 1) And &HFFFF&
End Sub

'================================================
' Cpu_xCLC
'================================================
Public Sub Cpu_xCLC()
    Cpu_C = 0
End Sub

'================================================
' Cpu_xCLD
'================================================
Public Sub Cpu_xCLD()
    Cpu_D = 0
End Sub

'================================================
' Cpu_xCLI
'================================================
Public Sub Cpu_xCLI()
    Cpu_I = 0
End Sub

'================================================
' Cpu_xCLV
'================================================
Public Sub Cpu_xCLV()
    Cpu_V = 0
End Sub

'================================================
' Cpu_xSEC
'================================================
Public Sub Cpu_xSEC()
    Cpu_C = 1
End Sub

'================================================
' Cpu_xSED
'================================================
Public Sub Cpu_xSED()
    Cpu_D = 1
End Sub

'================================================
' Cpu_xSEI
'================================================
Public Sub Cpu_xSEI()
    Cpu_I = 1
End Sub

'================================================
' Cpu_xTAX
'================================================
Public Sub Cpu_xTAX()
    Cpu_X = Cpu_A
    If ((Cpu_X) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_X) And &H80&
End Sub

'================================================
' Cpu_xTAY
'================================================
Public Sub Cpu_xTAY()
    Cpu_Y = Cpu_A
    If ((Cpu_Y) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_Y) And &H80&
End Sub

'================================================
' Cpu_xTSX
'================================================
Public Sub Cpu_xTSX()
    Cpu_X = Cpu_SP
    If ((Cpu_X) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_X) And &H80&
End Sub

'================================================
' Cpu_xTXA
'================================================
Public Sub Cpu_xTXA()
    Cpu_A = Cpu_X
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xTXS
'================================================
Public Sub Cpu_xTXS()
    Cpu_SP = Cpu_X
End Sub

'================================================
' Cpu_xTYA
'================================================
Public Sub Cpu_xTYA()
    Cpu_A = Cpu_Y
    If ((Cpu_A) And &HFF&) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    Cpu_N = (Cpu_A) And &H80&
End Sub

'================================================
' Cpu_xTRB
'================================================
Public Sub Cpu_xTRB()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    If (Cpu_A And value) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    value = value And (Cpu_A Xor &HFF&)
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((value) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (value) And &HFF&
    End If
End Sub

'================================================
' Cpu_xTSB
'================================================
Public Sub Cpu_xTSB()
    Dim value As Long
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        value = gRam(Cpu_Operand)
    Else
        value = Bus_PeekCPU(Cpu_Operand)
    End If
    If (Cpu_A And value) = 0 Then
        Cpu_Z = 1
    Else
        Cpu_Z = 0
    End If
    value = (value Or Cpu_A) And &HFF&
    If (Not gTestMode) And Cpu_Operand < &HFC00& Then
        gRam(Cpu_Operand) = CByte((value) And &HFF&)
    Else
        Bus_PokeCPU Cpu_Operand, (value) And &HFF&
    End If
End Sub

'================================================
' Cpu_xSTP
'================================================
Public Sub Cpu_xSTP()
    gSystemCPUSleep = True
End Sub

'================================================
' Cpu_xWAI
'================================================
Public Sub Cpu_xWAI()
    gSystemCPUSleep = True
End Sub

'================================================
' BranchIf
'================================================
Private Sub BranchIf(ByVal take As Boolean)
    Dim offset      As Long
    Dim nextPc      As Long
    Dim fallthrough As Long
    If Cpu_PageModeEnabled Then
        If (Cpu_PC And &HF&) <> 0 Then mPageDiscounts = mPageDiscounts + 1
    End If
    If take Then
        If (Not gTestMode) And Cpu_PC < &HFC00& Then
            offset = gRam(Cpu_PC)
        Else
            offset = Bus_PeekCPU(Cpu_PC)
        End If
        If offset >= &H80& Then offset = offset - &H100&
        fallthrough = (Cpu_PC + 1) And &HFFFF&
        nextPc = (fallthrough + offset) And &HFFFF&
        gSystemCycleCount = gSystemCycleCount + CPU_RDWR_CYC
        If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then
            gSystemCycleCount = gSystemCycleCount + CPU_RDWR_CYC
        End If
        Cpu_PC = nextPc
        If nextPc <> fallthrough Then mBranchTaken = True
    Else
        Cpu_PC = (Cpu_PC + 1) And &HFFFF&
    End If
End Sub

'================================================
' Cpu_xBCC
'================================================
Public Sub Cpu_xBCC()
    BranchIf (Cpu_C = 0)
End Sub

'================================================
' Cpu_xBCS
'================================================
Public Sub Cpu_xBCS()
    BranchIf (Cpu_C <> 0)
End Sub

'================================================
' Cpu_xBEQ
'================================================
Public Sub Cpu_xBEQ()
    BranchIf (Cpu_Z <> 0)
End Sub

'================================================
' Cpu_xBNE
'================================================
Public Sub Cpu_xBNE()
    BranchIf (Cpu_Z = 0)
End Sub

'================================================
' Cpu_xBMI
'================================================
Public Sub Cpu_xBMI()
    BranchIf (Cpu_N <> 0)
End Sub

'================================================
' Cpu_xBPL
'================================================
Public Sub Cpu_xBPL()
    BranchIf (Cpu_N = 0)
End Sub

'================================================
' Cpu_xBVC
'================================================
Public Sub Cpu_xBVC()
    BranchIf (Cpu_V = 0)
End Sub

'================================================
' Cpu_xBVS
'================================================
Public Sub Cpu_xBVS()
    BranchIf (Cpu_V <> 0)
End Sub

'================================================
' Cpu_xBRA
'================================================
Public Sub Cpu_xBRA()
    BranchIf True
End Sub
