Attribute VB_Name = "modLnxCpuOps"
Option Explicit

' Generated from the Handy 65C02 opcode table (zlib licence, K. Wilkins).
' Regenerate tools\cpu_ops_base.bas with tools\gen_cpu_ops.ps1, then run
' tools\gen_cpu_fast.ps1 to rebuild this optimized dispatcher and fast loop.
' Cpu_ExecuteOpcode is the generic dispatcher used for cold opcodes and
' trace/CPU-test paths. Cpu_RunLoop is the optimized frame/cycle loop
' with hot opcodes and CPU state held in module-local variables.

Private fBaseCyc        As Double
Private fCyc            As Long
Private fPC             As Long
Private fA              As Long
Private fX              As Long
Private fY              As Long
Private fSP             As Long
Private fN              As Long
Private fV              As Long
Private fD              As Long
Private fI              As Long
Private fZ              As Long
Private fC              As Long
Private fOp             As Long
Private fOperand        As Long
Private fStreamOpen     As Boolean
Private fRefreshAccum   As Long
Private fResetSeq       As Long
Private fDiscount       As Long
Private fInstrStart     As Long
Private fStopAtTarget   As Boolean
Private fTargetCycle    As Double
Private fTargetDelta    As Long
Private fNextTimerDelta As Long
Private fDmaNextDelta   As Long

'================================================
' Cpu_CeilDelta
'================================================
Private Function Cpu_CeilDelta(ByVal d As Double) As Long
    Dim i As Double
    If d <= 0# Then
        Cpu_CeilDelta = 0
    ElseIf d >= 2147483000# Then
        Cpu_CeilDelta = &H7FFFFFFF
    Else
        i = Int(d)
        If d > i Then
            Cpu_CeilDelta = CLng(i) + 1
        Else
            Cpu_CeilDelta = CLng(i)
        End If
    End If
End Function

'================================================
' Cpu_RecomputeThresholds
'================================================
Private Sub Cpu_RecomputeThresholds()
    If fStopAtTarget Then
        fTargetDelta = Cpu_CeilDelta(fTargetCycle - fBaseCyc)
    Else
        fTargetDelta = &H7FFFFFFF
    End If
    fNextTimerDelta = Cpu_CeilDelta(gNextTimerEvent - fBaseCyc)
    fDmaNextDelta = Cpu_CeilDelta(mLcdDmaNextCycle - fBaseCyc)
End Sub

'================================================
' Cpu_SyncOut
'================================================
Private Sub Cpu_SyncOut()
    gSystemCycleCount = fBaseCyc + CDbl(fCyc)
    Cpu_PC = fPC
    Cpu_A = fA
    Cpu_X = fX
    Cpu_Y = fY
    Cpu_SP = fSP
    Cpu_N = fN
    Cpu_V = fV
    Cpu_D = fD
    Cpu_I = fI
    Cpu_Z = fZ
    Cpu_C = fC
    Cpu_Opcode = fOp
    Cpu_Operand = fOperand
    mStreamOpen = fStreamOpen
    mRefreshAccum = CDbl(fRefreshAccum)
End Sub

'================================================
' Cpu_LoadState
'================================================
Private Sub Cpu_LoadState()
    fPC = Cpu_PC
    fA = Cpu_A
    fX = Cpu_X
    fY = Cpu_Y
    fSP = Cpu_SP
    fN = Cpu_N
    fV = Cpu_V
    fD = Cpu_D
    fI = Cpu_I
    fZ = Cpu_Z
    fC = Cpu_C
    fOp = Cpu_Opcode
    fOperand = Cpu_Operand
    fStreamOpen = mStreamOpen
End Sub

'================================================
' Cpu_LoadAndRebase
'================================================
Private Sub Cpu_LoadAndRebase()
    fBaseCyc = gSystemCycleCount
    fCyc = 0
    fRefreshAccum = CLng(mRefreshAccum)
    Cpu_LoadState
    fResetSeq = gCpuResetSeq
    fDiscount = 0
    Cpu_RecomputeThresholds
End Sub

'================================================
' Cpu_ResetReload
' Reload state and rebase the local cycle counter after a hardware
' power-down reset; the pending instruction's start stays on the old clock.
'================================================
Private Sub Cpu_ResetReload()
    Dim oldStartAbs As Double
    oldStartAbs = fBaseCyc + CDbl(fInstrStart)
    fBaseCyc = gSystemCycleCount
    fCyc = 0
    fInstrStart = CLng(oldStartAbs - fBaseCyc)
    Cpu_LoadState
    fRefreshAccum = CLng(mRefreshAccum)
    fResetSeq = gCpuResetSeq
    fDiscount = 0
    Cpu_RecomputeThresholds
End Sub

'================================================
' Cpu_AfterBus
' Called after a bus access in the hardware register window. Mikey reads
' can advance cycle time and a power-down reset can replace machine state.
'================================================
Private Sub Cpu_AfterBus()
    If gCpuResetSeq <> fResetSeq Then
        Cpu_ResetReload
    Else
        fCyc = CLng(gSystemCycleCount - fBaseCyc)
        Cpu_RecomputeThresholds
    End If
End Sub

'================================================
' Cpu_ExecuteOpcode
' Generated from the Handy 65C02 opcode table (zlib licence, K. Wilkins).
' Addressing and operation helpers live in modLnxCpu.bas.
'================================================
Public Sub Cpu_ExecuteOpcode()
    Select Case Cpu_Opcode
        Case &H00&
            gSystemCycleCount = gSystemCycleCount + (7 * CPU_RDWR_CYC)
            Cpu_xBRK
        Case &H01&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_X
            Cpu_xORA
        Case &H02&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H03&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H04&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xTSB
        Case &H05&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xORA
        Case &H06&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xASL
        Case &H07&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H08&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xPHP
        Case &H09&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xORA
        Case &H0A&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xASLA
        Case &H0B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H0C&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xTSB
        Case &H0D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xORA
        Case &H0E&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xASL
        Case &H0F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H10&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBPL
        Case &H11&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_Y
            Cpu_xORA
        Case &H12&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT
            Cpu_xORA
        Case &H13&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H14&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xTRB
        Case &H15&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xORA
        Case &H16&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xASL
        Case &H17&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H18&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xCLC
        Case &H19&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xORA
        Case &H1A&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xINCA
        Case &H1B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H1C&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xTRB
        Case &H1D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xORA
        Case &H1E&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xASL
        Case &H1F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H20&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xJSR
        Case &H21&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_X
            Cpu_xAND
        Case &H22&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H23&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H24&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xBIT
        Case &H25&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xAND
        Case &H26&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xROL
        Case &H27&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H28&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xPLP
        Case &H29&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xAND
        Case &H2A&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xROLA
        Case &H2B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H2C&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xBIT
        Case &H2D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xAND
        Case &H2E&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xROL
        Case &H2F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H30&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBMI
        Case &H31&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_Y
            Cpu_xAND
        Case &H32&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT
            Cpu_xAND
        Case &H33&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H34&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xBIT
        Case &H35&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xAND
        Case &H36&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xROL
        Case &H37&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H38&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xSEC
        Case &H39&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xAND
        Case &H3A&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xDECA
        Case &H3B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H3C&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xBIT
        Case &H3D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xAND
        Case &H3E&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xROL
        Case &H3F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H40&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xRTI
        Case &H41&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_X
            Cpu_xEOR
        Case &H42&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H43&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H44&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H45&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xEOR
        Case &H46&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xLSR
        Case &H47&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H48&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xPHA
        Case &H49&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xEOR
        Case &H4A&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xLSRA
        Case &H4B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H4C&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xJMP
        Case &H4D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xEOR
        Case &H4E&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xLSR
        Case &H4F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H50&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBVC
        Case &H51&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_Y
            Cpu_xEOR
        Case &H52&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT
            Cpu_xEOR
        Case &H53&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H54&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H55&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xEOR
        Case &H56&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xLSR
        Case &H57&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H58&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xCLI
        Case &H59&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xEOR
        Case &H5A&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xPHY
        Case &H5B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H5C&
            gSystemCycleCount = gSystemCycleCount + (8 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H5D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xEOR
        Case &H5E&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xLSR
        Case &H5F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H60&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xRTS
        Case &H61&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_X
            Cpu_xADC
        Case &H62&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H63&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H64&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xSTZ
        Case &H65&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xADC
        Case &H66&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xROR
        Case &H67&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H68&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xPLA
        Case &H69&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xADC
        Case &H6A&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xRORA
        Case &H6B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H6C&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_ABSOLUTE
            Cpu_xJMP
        Case &H6D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xADC
        Case &H6E&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xROR
        Case &H6F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H70&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBVS
        Case &H71&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_Y
            Cpu_xADC
        Case &H72&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT
            Cpu_xADC
        Case &H73&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H74&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xSTZ
        Case &H75&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xADC
        Case &H76&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xROR
        Case &H77&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H78&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xSEI
        Case &H79&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xADC
        Case &H7A&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xPLY
        Case &H7B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H7C&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_ABSOLUTE_X
            Cpu_xJMP
        Case &H7D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xADC
        Case &H7E&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xROR
        Case &H7F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H80&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBRA
        Case &H81&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_X
            Cpu_xSTA
        Case &H82&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H83&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H84&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xSTY
        Case &H85&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xSTA
        Case &H86&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xSTX
        Case &H87&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H88&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xDEY
        Case &H89&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xBIT
        Case &H8A&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xTXA
        Case &H8B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H8C&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xSTY
        Case &H8D&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xSTA
        Case &H8E&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xSTX
        Case &H8F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H90&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBCC
        Case &H91&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_Y
            Cpu_xSTA
        Case &H92&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT
            Cpu_xSTA
        Case &H93&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H94&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xSTY
        Case &H95&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xSTA
        Case &H96&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_Y
            Cpu_xSTX
        Case &H97&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H98&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xTYA
        Case &H99&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xSTA
        Case &H9A&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xTXS
        Case &H9B&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &H9C&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xSTZ
        Case &H9D&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xSTA
        Case &H9E&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xSTZ
        Case &H9F&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HA0&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xLDY
        Case &HA1&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_X
            Cpu_xLDA
        Case &HA2&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xLDX
        Case &HA3&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HA4&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xLDY
        Case &HA5&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xLDA
        Case &HA6&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xLDX
        Case &HA7&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HA8&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xTAY
        Case &HA9&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xLDA
        Case &HAA&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xTAX
        Case &HAB&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HAC&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xLDY
        Case &HAD&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xLDA
        Case &HAE&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xLDX
        Case &HAF&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HB0&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBCS
        Case &HB1&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_Y
            Cpu_xLDA
        Case &HB2&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT
            Cpu_xLDA
        Case &HB3&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HB4&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xLDY
        Case &HB5&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xLDA
        Case &HB6&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_Y
            Cpu_xLDX
        Case &HB7&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HB8&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xCLV
        Case &HB9&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xLDA
        Case &HBA&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xTSX
        Case &HBB&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HBC&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xLDY
        Case &HBD&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xLDA
        Case &HBE&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xLDX
        Case &HBF&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HC0&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xCPY
        Case &HC1&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_X
            Cpu_xCMP
        Case &HC2&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HC3&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HC4&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xCPY
        Case &HC5&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xCMP
        Case &HC6&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xDEC
        Case &HC7&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HC8&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xINY
        Case &HC9&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xCMP
        Case &HCA&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xDEX
        Case &HCB&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xWAI
        Case &HCC&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xCPY
        Case &HCD&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xCMP
        Case &HCE&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xDEC
        Case &HCF&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HD0&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBNE
        Case &HD1&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_Y
            Cpu_xCMP
        Case &HD2&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT
            Cpu_xCMP
        Case &HD3&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HD4&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HD5&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xCMP
        Case &HD6&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xDEC
        Case &HD7&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HD8&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xCLD
        Case &HD9&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xCMP
        Case &HDA&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xPHX
        Case &HDB&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xSTP
        Case &HDC&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HDD&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xCMP
        Case &HDE&
            gSystemCycleCount = gSystemCycleCount + (7 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xDEC
        Case &HDF&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HE0&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xCPX
        Case &HE1&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_X
            Cpu_xSBC
        Case &HE2&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HE3&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HE4&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xCPX
        Case &HE5&
            gSystemCycleCount = gSystemCycleCount + (3 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xSBC
        Case &HE6&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE
            Cpu_xINC
        Case &HE7&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HE8&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xINX
        Case &HE9&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xIMMEDIATE
            Cpu_xSBC
        Case &HEA&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xNOP
        Case &HEB&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HEC&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xCPX
        Case &HED&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xSBC
        Case &HEE&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE
            Cpu_xINC
        Case &HEF&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HF0&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xBEQ
        Case &HF1&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT_Y
            Cpu_xSBC
        Case &HF2&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xINDIRECT
            Cpu_xSBC
        Case &HF3&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HF4&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HF5&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xSBC
        Case &HF6&
            gSystemCycleCount = gSystemCycleCount + (6 * CPU_RDWR_CYC)
            Cpu_xZEROPAGE_X
            Cpu_xINC
        Case &HF7&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HF8&
            gSystemCycleCount = gSystemCycleCount + (2 * CPU_RDWR_CYC)
            Cpu_xSED
        Case &HF9&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_Y
            Cpu_xSBC
        Case &HFA&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xPLX
        Case &HFB&
            gSystemCycleCount = gSystemCycleCount + (1 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HFC&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
        Case &HFD&
            gSystemCycleCount = gSystemCycleCount + (4 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xSBC
        Case &HFE&
            gSystemCycleCount = gSystemCycleCount + (7 * CPU_RDWR_CYC)
            Cpu_xABSOLUTE_X
            Cpu_xINC
        Case &HFF&
            gSystemCycleCount = gSystemCycleCount + (5 * CPU_RDWR_CYC)
            Cpu_xILLEGAL
    End Select
End Sub

'================================================
' Cpu_RunLoop
' Optimized execution loop used by Emu_RunFrame and Emu_RunCycles.
'================================================
Public Function Cpu_RunLoop(ByVal targetCycle As Double, ByVal stopAtTarget As Boolean, ByVal instructionLimit As Long) As Boolean
    Dim addr        As Long
    Dim base        As Long
    Dim value       As Long
    Dim lo          As Long
    Dim hi          As Long
    Dim zp          As Long
    Dim c           As Long
    Dim sum         As Long
    Dim oldC        As Long
    Dim offset      As Long
    Dim nextPc      As Long
    Dim fallthrough As Long
    Dim ps          As Long
    Dim branchTaken As Boolean
    Dim lGuard      As Long
    Dim dmaStall    As Long
#If EMU_DEBUG Then
    Dim t0 As Double
#End If
    fStopAtTarget = stopAtTarget
    fTargetCycle = targetCycle
    Cpu_LoadAndRebase
    lGuard = 0
    Do
        If fStopAtTarget Then
            If fCyc >= fTargetDelta Then GoTo RunDone
        Else
            If gScreenUpdateRequired Then GoTo RunDone
        End If
        If gSystemHalt Then GoTo RunStopped
        If fCyc >= fNextTimerDelta Then
#If EMU_DEBUG Then
            t0 = ProfNow()
            gDbgMikieCalls = gDbgMikieCalls + 1
#End If
            Cpu_SyncOut
            Mikie_Update
            Cpu_LoadAndRebase
#If EMU_DEBUG Then
            gProfMikie = gProfMikie + (ProfNow() - t0)
#End If
        End If
#If EMU_DEBUG Then
        t0 = ProfNow()
#End If
        fInstrStart = fCyc
        If gSystemIRQ And (fI = 0) Then
                gRam(&H100& + (fSP And &HFF&)) = CByte(ShrU(fPC, 8) And &HFF&)
                fSP = (fSP - 1) And &HFF&
                gRam(&H100& + (fSP And &HFF&)) = CByte(fPC And &HFF&)
                fSP = (fSP - 1) And &HFF&
                ps = &H20&
                If fN <> 0 Then ps = ps Or &H80&
                If fV <> 0 Then ps = ps Or &H40&
                If fD <> 0 Then ps = ps Or &H8&
                If fI <> 0 Then ps = ps Or &H4&
                If fZ <> 0 Then ps = ps Or &H2&
                If fC <> 0 Then ps = ps Or &H1&
                gRam(&H100& + (fSP And &HFF&)) = CByte(ps And &HEF&)
                fSP = (fSP - 1) And &HFF&
                fI = 1
                fD = 0
                fPC = Cpu_PeekW(IRQ_VECTOR)
                gSystemCPUSleep_Saved = gSystemCPUSleep
                gSystemCPUSleep = False
                fCyc = fCyc + (7 * CPU_RDWR_CYC)
                gIRQEntryCycle = fBaseCyc + CDbl(fCyc)
                gSystemIRQ = False
                fStreamOpen = False
            End If
            If (Not gSystemCPUSleep) And (Not gSystemHalt) Then
                branchTaken = False
                fDiscount = -(Cpu_PageModeEnabled And fStreamOpen And ((fPC And &HF&) <> 0))
                If fPC < &HFC00& Then
                    fOp = gRam(fPC)
                ElseIf fPC >= &HFE00& Then
                    fOp = Bus_PeekCPU(fPC) And &HFF&
                Else
                    gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                    fOp = Bus_PeekCPU(fPC) And &HFF&
                    Cpu_AfterBus
                End If
                fPC = (fPC + 1) And &HFFFF&
                Select Case fOp
                    Case &HCA&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fX = (fX - 1) And &HFF&
                        fZ = -(fX = 0)
                        fN = fX And &H80&
                    Case &H10&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fN = 0 Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case &H95&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        addr = (addr + fX) And &HFF&
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        gRam(addr) = CByte(fA And &HFF&)
                    Case &HB5&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        addr = (addr + fX) And &HFF&
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        value = gRam(addr)
                        fA = value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &HD0&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fZ = 0 Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case &H75&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        addr = (addr + fX) And &HFF&
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        If fD <> 0 Then
                            Cpu_SyncOut
                            Cpu_xADC
                            If gCpuResetSeq <> fResetSeq Then
                                Cpu_ResetReload
                            Else
                                Cpu_LoadState
                                fCyc = CLng(gSystemCycleCount - fBaseCyc)
                                Cpu_RecomputeThresholds
                            End If
                        Else
                            value = gRam(addr)
                            c = -(fC <> 0)
                            sum = fA + value + c
                            fV = -(((fA Xor value) And &H80&) = 0 And (((fA Xor sum) And &H80&) <> 0))
                            fC = -((sum And &HFF00&) <> 0)
                            fA = sum And &HFF&
                            fZ = -(fA = 0)
                            fN = fA And &H80&
                        End If
                    Case &H36&
                        fCyc = fCyc + (6 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        addr = (addr + fX) And &HFF&
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        value = gRam(addr)
                        oldC = fC
                        fC = value And &H80&
                        value = ((value * 2) Or -(oldC <> 0)) And &HFF&
                        gRam(addr) = CByte(value)
                        fZ = -(value = 0)
                        fN = value And &H80&
                    Case &HE6&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        value = gRam(addr)
                        value = (value + 1) And &HFF&
                        gRam(addr) = CByte(value)
                        fZ = -(value = 0)
                        fN = value And &H80&
                    Case &HFD&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            base = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        addr = (base + fX) And &HFFFF&
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If ((base Xor addr) And &HFF00&) <> 0 Then fCyc = fCyc + CPU_RDWR_CYC
                        If fD <> 0 Then
                            Cpu_SyncOut
                            Cpu_xSBC
                            If gCpuResetSeq <> fResetSeq Then
                                Cpu_ResetReload
                            Else
                                Cpu_LoadState
                                fCyc = CLng(gSystemCycleCount - fBaseCyc)
                                Cpu_RecomputeThresholds
                            End If
                        Else
                            If addr < &HFC00& Then
                                value = gRam(addr)
                            ElseIf addr >= &HFE00& Then
                                value = Bus_PeekCPU(addr)
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                value = Bus_PeekCPU(addr)
                                Cpu_AfterBus
                            End If
                            c = -(fC = 0)
                            sum = fA - value - c
                            fV = -(((fA Xor value) And (fA Xor sum) And &H80&) <> 0)
                            fC = -((sum And &HFF00&) = 0)
                            fA = sum And &HFF&
                            fZ = -(fA = 0)
                            fN = fA And &H80&
                        End If
                    Case &HA8&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fY = fA
                        fZ = -(fY = 0)
                        fN = fY And &H80&
                    Case &HB9&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            base = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        addr = (base + fY) And &HFFFF&
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If ((base Xor addr) And &HFF00&) <> 0 Then fCyc = fCyc + CPU_RDWR_CYC
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fA = value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H65&
                        fCyc = fCyc + (3 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        If fD <> 0 Then
                            Cpu_SyncOut
                            Cpu_xADC
                            If gCpuResetSeq <> fResetSeq Then
                                Cpu_ResetReload
                            Else
                                Cpu_LoadState
                                fCyc = CLng(gSystemCycleCount - fBaseCyc)
                                Cpu_RecomputeThresholds
                            End If
                        Else
                            value = gRam(addr)
                            c = -(fC <> 0)
                            sum = fA + value + c
                            fV = -(((fA Xor value) And &H80&) = 0 And (((fA Xor sum) And &H80&) <> 0))
                            fC = -((sum And &HFF00&) <> 0)
                            fA = sum And &HFF&
                            fZ = -(fA = 0)
                            fN = fA And &H80&
                        End If
                    Case &H18&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fC = 0
                    Case &HF0&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fZ <> 0 Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case &HAD&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fA = value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H2C&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr)
                            Cpu_AfterBus
                        End If
                        fZ = -((fA And value) = 0)
                        fN = value And &H80&
                        fV = value And &H40&
                    Case &H88&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fY = (fY - 1) And &HFF&
                        fZ = -(fY = 0)
                        fN = fY And &H80&
                    Case &H6D&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If fD <> 0 Then
                            Cpu_SyncOut
                            Cpu_xADC
                            If gCpuResetSeq <> fResetSeq Then
                                Cpu_ResetReload
                            Else
                                Cpu_LoadState
                                fCyc = CLng(gSystemCycleCount - fBaseCyc)
                                Cpu_RecomputeThresholds
                            End If
                        Else
                            If addr < &HFC00& Then
                                value = gRam(addr)
                            ElseIf addr >= &HFE00& Then
                                value = Bus_PeekCPU(addr)
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                value = Bus_PeekCPU(addr)
                                Cpu_AfterBus
                            End If
                            c = -(fC <> 0)
                            sum = fA + value + c
                            fV = -(((fA Xor value) And &H80&) = 0 And (((fA Xor sum) And &H80&) <> 0))
                            fC = -((sum And &HFF00&) <> 0)
                            fA = sum And &HFF&
                            fZ = -(fA = 0)
                            fN = fA And &H80&
                        End If
                    Case &H29&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        addr = fPC
                        fOperand = addr
                        fPC = (fPC + 1) And &HFFFF&
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr)
                            Cpu_AfterBus
                        End If
                        fA = fA And value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &HC8&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fY = (fY + 1) And &HFF&
                        fZ = -(fY = 0)
                        fN = fY And &H80&
                    Case &H91&
                        fCyc = fCyc + (6 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            zp = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            zp = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            zp = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        base = CLng(gRam(zp)) Or (CLng(gRam(zp + 1)) * &H100&)
                        addr = (base + fY) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(fA And &HFF&)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, fA And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, fA And &HFF&
                            Cpu_AfterBus
                        End If
                    Case &HE8&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fX = (fX + 1) And &HFF&
                        fZ = -(fX = 0)
                        fN = fX And &H80&
                    Case &H55&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        addr = (addr + fX) And &HFF&
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        value = gRam(addr)
                        fA = fA Xor value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H92&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            zp = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            zp = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            zp = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        addr = CLng(gRam(zp)) Or (CLng(gRam(zp + 1)) * &H100&)
                        fOperand = addr
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(fA And &HFF&)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, fA And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, fA And &HFF&
                            Cpu_AfterBus
                        End If
                    Case &HA0&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        addr = fPC
                        fOperand = addr
                        fPC = (fPC + 1) And &HFFFF&
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fY = value
                        fZ = -(fY = 0)
                        fN = fY And &H80&
                    Case &H20&
                        fCyc = fCyc + (6 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        value = (fPC - 1) And &HFFFF&
                        gRam(&H100& + (fSP And &HFF&)) = CByte(ShrU(value, 8))
                        fSP = (fSP - 1) And &HFF&
                        gRam(&H100& + (fSP And &HFF&)) = CByte(value And &HFF&)
                        fSP = (fSP - 1) And &HFF&
                        fPC = addr And &HFFFF&
                    Case &H60&
                        fCyc = fCyc + (6 * CPU_RDWR_CYC)
                        fSP = (fSP + 1) And &HFF&
                        lo = gRam(&H100& + fSP)
                        fSP = (fSP + 1) And &HFF&
                        hi = gRam(&H100& + fSP)
                        fPC = ((lo Or (hi * &H100&)) + 1) And &HFFFF&
                    Case &H90&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fC = 0 Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case &H8D&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(fA And &HFF&)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, fA And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, fA And &HFF&
                            Cpu_AfterBus
                        End If
                    Case &HA2&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        addr = fPC
                        fOperand = addr
                        fPC = (fPC + 1) And &HFFFF&
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fX = value
                        fZ = -(fX = 0)
                        fN = fX And &H80&
                    Case &HA5&
                        fCyc = fCyc + (3 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        value = gRam(addr)
                        fA = value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &HC6&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        value = gRam(addr)
                        value = (value - 1) And &HFF&
                        gRam(addr) = CByte(value)
                        fZ = -(value = 0)
                        fN = value And &H80&
                    Case &HBD&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            base = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        addr = (base + fX) And &HFFFF&
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If ((base Xor addr) And &HFF00&) <> 0 Then fCyc = fCyc + CPU_RDWR_CYC
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fA = value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H99&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            base = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        addr = (base + fY) And &HFFFF&
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(fA And &HFF&)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, fA And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, fA And &HFF&
                            Cpu_AfterBus
                        End If
                    Case &HB1&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            zp = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            zp = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            zp = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        base = CLng(gRam(zp)) Or (CLng(gRam(zp + 1)) * &H100&)
                        addr = (base + fY) And &HFFFF&
                        fOperand = addr
                        If ((base Xor addr) And &HFF00&) <> 0 Then fCyc = fCyc + CPU_RDWR_CYC
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fA = value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H9D&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            base = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        addr = (base + fX) And &HFFFF&
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(fA And &HFF&)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, fA And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, fA And &HFF&
                            Cpu_AfterBus
                        End If
                    Case &HB2&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            zp = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            zp = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            zp = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        addr = CLng(gRam(zp)) Or (CLng(gRam(zp + 1)) * &H100&)
                        fOperand = addr
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fA = value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H06&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        value = gRam(addr)
                        fC = value And &H80&
                        value = (value * 2) And &HFF&
                        fZ = -(value = 0)
                        fN = value And &H80&
                        gRam(addr) = CByte(value)
                    Case &HCD&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr)
                            Cpu_AfterBus
                        End If
                        fC = -(fA >= value)
                        fZ = -(((fA - value) And &HFF&) = 0)
                        fN = (fA - value) And &H80&
                    Case &H85&
                        fCyc = fCyc + (3 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        gRam(addr) = CByte(fA And &HFF&)
                    Case &H2A&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        oldC = fC
                        fC = fA And &H80&
                        fA = ((fA * 2) Or -(oldC <> 0)) And &HFF&
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &HCE&
                        fCyc = fCyc + (6 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr)
                            Cpu_AfterBus
                        End If
                        value = (value - 1) And &HFF&
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(value)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, value
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, value
                            Cpu_AfterBus
                        End If
                        fZ = -(value = 0)
                        fN = value And &H80&
                    Case &H8E&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(fX And &HFF&)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, fX And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, fX And &HFF&
                            Cpu_AfterBus
                        End If
                    Case &H4A&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fC = fA And &H1&
                        fA = ShrU(fA, 1) And &H7F&
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H46&
                        fCyc = fCyc + (5 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        value = gRam(addr)
                        fC = value And &H1&
                        value = ShrU(value, 1) And &H7F&
                        gRam(addr) = CByte(value)
                        fZ = -(value = 0)
                        fN = value And &H80&
                    Case &H8A&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fA = fX
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &HAE&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fX = value
                        fZ = -(fX = 0)
                        fN = fX And &H80&
                    Case &H86&
                        fCyc = fCyc + (3 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        gRam(addr) = CByte(fX And &HFF&)
                    Case &H0A&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fC = fA And &H80&
                        fA = (fA * 2) And &HFF&
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &HE0&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        addr = fPC
                        fOperand = addr
                        fPC = (fPC + 1) And &HFFFF&
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr)
                            Cpu_AfterBus
                        End If
                        fC = -(fX >= value)
                        fZ = -(((fX - value) And &HFF&) = 0)
                        fN = (fX - value) And &H80&
                    Case &H7D&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            base = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        addr = (base + fX) And &HFFFF&
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If ((base Xor addr) And &HFF00&) <> 0 Then fCyc = fCyc + CPU_RDWR_CYC
                        If fD <> 0 Then
                            Cpu_SyncOut
                            Cpu_xADC
                            If gCpuResetSeq <> fResetSeq Then
                                Cpu_ResetReload
                            Else
                                Cpu_LoadState
                                fCyc = CLng(gSystemCycleCount - fBaseCyc)
                                Cpu_RecomputeThresholds
                            End If
                        Else
                            If addr < &HFC00& Then
                                value = gRam(addr)
                            ElseIf addr >= &HFE00& Then
                                value = Bus_PeekCPU(addr)
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                value = Bus_PeekCPU(addr)
                                Cpu_AfterBus
                            End If
                            c = -(fC <> 0)
                            sum = fA + value + c
                            fV = -(((fA Xor value) And &H80&) = 0 And (((fA Xor sum) And &H80&) <> 0))
                            fC = -((sum And &HFF00&) <> 0)
                            fA = sum And &HFF&
                            fZ = -(fA = 0)
                            fN = fA And &H80&
                        End If
                    Case &H68&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fSP = (fSP + 1) And &HFF&
                        fA = gRam(&H100& + fSP)
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H48&
                        fCyc = fCyc + (3 * CPU_RDWR_CYC)
                        gRam(&H100& + (fSP And &HFF&)) = CByte(fA And &HFF&)
                        fSP = (fSP - 1) And &HFF&
                    Case &H1E&
                        fCyc = fCyc + (6 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            base = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            base = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        addr = (base + fX) And &HFFFF&
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If ((base Xor addr) And &HFF00&) <> 0 Then fCyc = fCyc + CPU_RDWR_CYC
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr)
                            Cpu_AfterBus
                        End If
                        fC = value And &H80&
                        value = (value * 2) And &HFF&
                        fZ = -(value = 0)
                        fN = value And &H80&
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(value)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, value
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, value
                            Cpu_AfterBus
                        End If
                    Case &HDA&
                        fCyc = fCyc + (3 * CPU_RDWR_CYC)
                        gRam(&H100& + (fSP And &HFF&)) = CByte(fX And &HFF&)
                        fSP = (fSP - 1) And &HFF&
                    Case &HFA&
                        fCyc = fCyc + (4 * CPU_RDWR_CYC)
                        fSP = (fSP + 1) And &HFF&
                        fX = gRam(&H100& + fSP)
                        fZ = -(fX = 0)
                        fN = fX And &H80&
                    Case &HA9&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        addr = fPC
                        fOperand = addr
                        fPC = (fPC + 1) And &HFFFF&
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr) And &HFF&
                            Cpu_AfterBus
                        End If
                        fA = value
                        fZ = -(fA = 0)
                        fN = fA And &H80&
                    Case &H69&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        addr = fPC
                        fOperand = addr
                        fPC = (fPC + 1) And &HFFFF&
                        If fD <> 0 Then
                            Cpu_SyncOut
                            Cpu_xADC
                            If gCpuResetSeq <> fResetSeq Then
                                Cpu_ResetReload
                            Else
                                Cpu_LoadState
                                fCyc = CLng(gSystemCycleCount - fBaseCyc)
                                Cpu_RecomputeThresholds
                            End If
                        Else
                            If addr < &HFC00& Then
                                value = gRam(addr)
                            ElseIf addr >= &HFE00& Then
                                value = Bus_PeekCPU(addr)
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                value = Bus_PeekCPU(addr)
                                Cpu_AfterBus
                            End If
                            c = -(fC <> 0)
                            sum = fA + value + c
                            fV = -(((fA Xor value) And &H80&) = 0 And (((fA Xor sum) And &H80&) <> 0))
                            fC = -((sum And &HFF00&) <> 0)
                            fA = sum And &HFF&
                            fZ = -(fA = 0)
                            fN = fA And &H80&
                        End If
                    Case &HEE&
                        fCyc = fCyc + (6 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        If addr < &HFC00& Then
                            value = gRam(addr)
                        ElseIf addr >= &HFE00& Then
                            value = Bus_PeekCPU(addr)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            value = Bus_PeekCPU(addr)
                            Cpu_AfterBus
                        End If
                        value = (value + 1) And &HFF&
                        If addr < &HFC00& Then
                            gRam(addr) = CByte(value)
                        ElseIf addr >= &HFE00& Then
                            Bus_PokeCPU addr, value
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            Bus_PokeCPU addr, value
                            Cpu_AfterBus
                        End If
                        fZ = -(value = 0)
                        fN = value And &H80&
                    Case &H64&
                        fCyc = fCyc + (3 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fPC < &HFC00& Then
                            addr = gRam(fPC)
                        ElseIf fPC >= &HFE00& Then
                            addr = Bus_PeekCPU(fPC) And &HFF&
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = Bus_PeekCPU(fPC) And &HFF&
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 1) And &HFFFF&
                        fOperand = addr
                        gRam(addr) = CByte(0)
                    Case &H4C&
                        fCyc = fCyc + (3 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And (((fPC + 1) And &HF&) <> 0))
                        If fPC < &HFBFF& Then
                            addr = CLng(gRam(fPC)) Or (CLng(gRam(fPC + 1)) * &H100&)
                        ElseIf fPC >= &HFE00& Then
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                        Else
                            gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                            addr = (Bus_PeekCPU(fPC) And &HFF&) Or ((Bus_PeekCPU((fPC + 1) And &HFFFF&) And &HFF&) * &H100&)
                            Cpu_AfterBus
                        End If
                        fPC = (fPC + 2) And &HFFFF&
                        fOperand = addr
                        fPC = addr And &HFFFF&
                    Case &H30&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fN <> 0 Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case &H50&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fV = 0 Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case &H70&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fV <> 0 Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case &HB0&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If fC <> 0 Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case &H80&
                        fCyc = fCyc + (2 * CPU_RDWR_CYC)
                        fDiscount = fDiscount - (Cpu_PageModeEnabled And ((fPC And &HF&) <> 0))
                        If True Then
                            If fPC < &HFC00& Then
                                offset = gRam(fPC)
                            ElseIf fPC >= &HFE00& Then
                                offset = Bus_PeekCPU(fPC) And &HFF&
                            Else
                                gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                                offset = Bus_PeekCPU(fPC) And &HFF&
                                Cpu_AfterBus
                            End If
                            offset = (offset Xor &H80&) - &H80&
                            fallthrough = (fPC + 1) And &HFFFF&
                            nextPc = (fallthrough + offset) And &HFFFF&
                            fCyc = fCyc + CPU_RDWR_CYC
                            If (nextPc And &HFF00&) <> (fallthrough And &HFF00&) Then fCyc = fCyc + CPU_RDWR_CYC
                            fPC = nextPc
                            branchTaken = (nextPc <> fallthrough)
                        Else
                            fPC = (fPC + 1) And &HFFFF&
                        End If
                    Case Else
                        Cpu_SyncOut
                        mPageDiscounts = fDiscount
                        mBranchTaken = False
                        Cpu_ExecuteOpcode
                        If gCpuResetSeq <> fResetSeq Then
                            Cpu_ResetReload
                        Else
                            Cpu_LoadState
                            fCyc = CLng(gSystemCycleCount - fBaseCyc) - mPageDiscounts
                            Cpu_RecomputeThresholds
                        End If
                        fDiscount = 0
                        branchTaken = mBranchTaken
                End Select
                fPC = fPC And &HFFFF&
                fCyc = fCyc - fDiscount
                fStreamOpen = (mPageStreamOpenOp(fOp) <> 0) And Not branchTaken
                dmaStall = 0
                If mLcdDmaBurstsLeft > 0 Then
                    If fCyc >= fDmaNextDelta Then
                        gSystemCycleCount = fBaseCyc + CDbl(fCyc)
                        dmaStall = Mikie_PollLcdDmaStall()
                        fDmaNextDelta = Cpu_CeilDelta(mLcdDmaNextCycle - fBaseCyc)
                    End If
                End If
                fCyc = fCyc + dmaStall
                fRefreshAccum = fRefreshAccum + (fCyc - fInstrStart)
                Do While fRefreshAccum >= 256
                    fCyc = fCyc + 4
                    fRefreshAccum = fRefreshAccum - 256
                Loop
            End If
#If EMU_DEBUG Then
        gProfCpu = gProfCpu + (ProfNow() - t0)
#End If
        If gSystemCPUSleep Then
            fBaseCyc = gNextTimerEvent
            fCyc = 0
            Cpu_RecomputeThresholds
        End If
        lGuard = lGuard + 1
        If lGuard > instructionLimit Then
            If stopAtTarget Then
                gLastError = "Cycle guard expired"
            Else
                gLastError = "Frame guard expired"
            End If
            GoTo RunStopped
        End If
    Loop
RunDone:
    Cpu_SyncOut
    Cpu_RunLoop = True
    Exit Function
RunStopped:
    Cpu_SyncOut
End Function
