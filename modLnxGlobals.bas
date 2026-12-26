Attribute VB_Name = "modLnxGlobals"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxGlobals
' Purpose: Shared constants and machine state for LNXEmuVB6.
' ============================================================================

Public Const CPU_RDWR_CYC         As Long = 5
Public Const HANDY_SYSTEM_FREQ    As Long = 16000000
Public Const HANDY_SCREEN_WIDTH   As Long = 160
Public Const HANDY_SCREEN_HEIGHT  As Long = 102
Public Const LNX_AUDIO_RATE       As Long = 44100
Public Const MMAP_SUSIE_DISABLE   As Long = &H1&
Public Const MMAP_MIKIE_DISABLE   As Long = &H2&
Public Const MMAP_ROM_DISABLE     As Long = &H4&
Public Const MMAP_VECTORS_DISABLE As Long = &H8&
Public Const CART_NO_ROTATE       As Long = 0
Public Const CART_ROTATE_LEFT     As Long = 1
Public Const CART_ROTATE_RIGHT    As Long = 2
Public Const BOOT_VECTOR          As Long = &HFFFC&
Public Const IRQ_VECTOR           As Long = &HFFFE&

Public Cpu_A                      As Long
Public Cpu_X                      As Long
Public Cpu_Y                      As Long
Public Cpu_SP                     As Long
Public Cpu_PC                     As Long
Public Cpu_Opcode                 As Long
Public Cpu_Operand                As Long
Public Cpu_N                      As Long
Public Cpu_V                      As Long
Public Cpu_B                      As Long
Public Cpu_D                      As Long
Public Cpu_I                      As Long
Public Cpu_Z                      As Long
Public Cpu_C                      As Long
Public Cpu_IRQActive              As Long
Public Cpu_BCD0(0 To 255)         As Long
Public Cpu_BCD1(0 To 255)         As Long
Public gSystemCycleCount          As Double
Public gLastRunCycleCount         As Double
Public gNextTimerEvent            As Double
Public gCPUWakeupTime             As Double
Public gIRQEntryCycle             As Double
Public gCPUBootAddress            As Long
Public gSystemIRQ                 As Boolean
Public gSystemNMI                 As Boolean
Public gSystemCPUSleep            As Boolean
Public gSystemCPUSleep_Saved      As Boolean
Public gSystemHalt                As Boolean
Public gCpuResetSeq               As Long
Public gFrameCount                As Long
Public gScreenUpdateRequired      As Boolean
Public gMemMapValue               As Long
Public gRam(0 To 65535)           As Byte
Public gBios(0 To 511)            As Byte
Public gBiosValid                 As Boolean
Public gLastFrameDib(0 To 16319)  As Long
Public gLinePalDib(0 To 1631)     As Long
Public gFrameRam(0 To 8239)       As Byte
Public gLastError                 As String
Public gCartLoaded                As Boolean
Public gRomCrc32                  As Long
Public gCartTitle                 As String
Public gCartManufacturer          As String
Public gCartRotation              As Long
Public gLoadedMediaHash           As String
Public gAudioEnabled              As Boolean
Public gFrameReady                As Boolean
Public gTestMode                  As Boolean
Public gContinuousMode            As Boolean
Public gUseAudio                  As Boolean
Public gMuted                     As Boolean
Public gMasterVolume              As Long
Public gGamepadEnabled            As Boolean
Public gBilinearFilter            As Boolean
Public gFullscreenTopmost         As Boolean
Public gUiSlot                    As Long
Public gAutoResume                As Boolean
Public gUiHudEnabled              As Boolean
Public gUiHudMode                 As Long
Public gUiHudCorner               As Long
Public gUiNotifyEnabled           As Boolean
Public gUiPointerMode             As Long
Public gLetterboxR                As Long
Public gLetterboxG                As Long
Public gLetterboxB                As Long
Public gRomDir                    As String
Public gCartPath                  As String
Public gBootPath                  As String
#If EMU_DEBUG Then
Public gDebugTrace                As Boolean
Public gTraceRing(0 To 255)       As Long
Public gTraceIdx                  As Long
Public gTraceCapOn                As Boolean
Public gTraceCapTarget            As Long
Public gTraceCapCount             As Long
Public gTraceCapBufA(0 To 499999) As Long
Public gTraceCapBufB(0 To 499999) As Long
Public gProfMikie                 As Double
Public gProfCpu                   As Double
Public gProfSuzy                  As Double
Public gProfVideo                 As Double
Public gProfAudio                 As Double
Public gDbgMikieCalls             As Long
Public gDbgSoundCalls             As Long
Public gDbgSamples                As Long
Public gDbgJoyReads               As Long
Public gDbgJoyNonZero             As Long
Public gDbgJoyLast                As Long
#End If
