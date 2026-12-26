Attribute VB_Name = "modLnxState"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxState
' Purpose: Versioned save states tied to the cartridge CRC.
' States are written at frame boundaries and include CPU, RAM, cartridge,
' Mikey, Suzy and the captured RGB frame.
' ============================================================================

Private Const STATE_MAGIC   As String = "LNXST001"
Private Const STATE_VERSION As Long = 4

'================================================
' St_PutBlob
' Raw byte blobs are transferred in 4 KiB fixed chunks. Using Binary Put/Get on
' fixed Byte arrays avoids string length-prefix and Unicode conversion pitfalls.
'================================================
Private Sub St_PutBlob(ByVal f As Long, ByVal lSrcPtr As Long, ByVal lCount As Long)
    Dim aChunk(0 To 4095) As Byte
    Dim lOff              As Long
    Dim ln                As Long
    Put #f, , lCount
    lOff = 0
    Do While lOff < lCount
        ln = lCount - lOff
        If ln > 4096 Then ln = 4096
        CopyMemory aChunk(0), ByVal (lSrcPtr + lOff), ln
        Put #f, , aChunk
        lOff = lOff + ln
    Loop
End Sub

'================================================
' St_GetBlob
'================================================
Private Function St_GetBlob(ByVal f As Long, ByVal lDstPtr As Long, ByVal lMaxCount As Long, ByRef lGot As Long) As Boolean
    Dim aChunk(0 To 4095) As Byte
    Dim lCount            As Long
    Dim lOff              As Long
    Dim ln                As Long
    Get #f, , lCount
    If lCount < 0 Or lCount > lMaxCount Then Exit Function
    lOff = 0
    Do While lOff < lCount
        Get #f, , aChunk
        ln = lCount - lOff
        If ln > 4096 Then ln = 4096
        CopyMemory ByVal (lDstPtr + lOff), aChunk(0), ln
        lOff = lOff + ln
    Loop
    lGot = lCount
    St_GetBlob = True
End Function

'================================================
' St_PutBytes
'================================================
Public Sub St_PutBytes(ByVal f As Long, ByRef aData() As Byte, ByVal lCount As Long)
    Dim lLen As Long
    lLen = UBound(aData) - LBound(aData) + 1
    If lCount > lLen Then lCount = lLen
    St_PutBlob f, VarPtr(aData(LBound(aData))), lCount
End Sub

'================================================
' St_GetBytes
'================================================
Public Function St_GetBytes(ByVal f As Long, ByRef aData() As Byte) As Boolean
    Dim lCount            As Long
    Dim aChunk(0 To 4095) As Byte
    Dim lOff              As Long
    Dim ln                As Long
    Get #f, , lCount
    If lCount < 0 Or lCount > 8388608 Then Exit Function
    ReDim aData(0 To IIfLng(lCount = 0, 0, lCount - 1))
    lOff = 0
    Do While lOff < lCount
        Get #f, , aChunk
        ln = lCount - lOff
        If ln > 4096 Then ln = 4096
        CopyMemory ByVal (VarPtr(aData(0)) + lOff), aChunk(0), ln
        lOff = lOff + ln
    Loop
    St_GetBytes = True
End Function

'================================================
' IIfLng
'================================================
Private Function IIfLng(ByVal cond As Boolean, ByVal a As Long, ByVal b As Long) As Long
    If cond Then IIfLng = a Else IIfLng = b
End Function

'================================================
' St_GetBytesFixed
' Reads a counted byte blob into a fixed array (RAM) without resizing it.
'================================================
Public Function St_GetBytesFixed(ByVal f As Long, ByRef aData() As Byte) As Long
    Dim lGot As Long
    If Not St_GetBlob(f, VarPtr(aData(LBound(aData))), UBound(aData) - LBound(aData) + 1, lGot) Then
        St_GetBytesFixed = -1
    Else
        St_GetBytesFixed = lGot
    End If
End Function

'================================================
' St_PutLongs
'================================================
Public Sub St_PutLongs(ByVal f As Long, ByRef aData() As Long, ByVal lCount As Long)
    St_PutBlob f, VarPtr(aData(LBound(aData))), lCount * 4
End Sub

'================================================
' St_GetLongs
'================================================
Public Function St_GetLongs(ByVal f As Long, ByRef aData() As Long) As Boolean
    Dim lGot As Long
    St_GetLongs = St_GetBlob(f, VarPtr(aData(LBound(aData))), (UBound(aData) - LBound(aData) + 1) * 4, lGot)
End Function

'================================================
' Lnx_StateSave
'================================================
Public Function Lnx_StateSave(ByVal sPath As String) As Boolean
    Dim f As Long
    On Error GoTo Fail
    If Not gCartLoaded Then
        gLastError = "No cartridge loaded."
        Exit Function
    End If
    f = FreeFile
    Open sPath For Binary Access Write As #f
    Put #f, , STATE_MAGIC
    Put #f, , STATE_VERSION
    Put #f, , gCartCrc
    Put #f, , gFrameCount
    Put #f, , gSystemCycleCount
    Put #f, , gLastRunCycleCount
    Put #f, , gNextTimerEvent
    Put #f, , gCPUWakeupTime
    Put #f, , gIRQEntryCycle
    Put #f, , gCPUBootAddress
    Put #f, , gSystemIRQ
    Put #f, , gSystemNMI
    Put #f, , gSystemCPUSleep
    Put #f, , gSystemCPUSleep_Saved
    Put #f, , gSystemHalt
    Put #f, , gScreenUpdateRequired
    Put #f, , gMemMapValue
    Put #f, , gCartRotation
    Put #f, , gFrameReady
    Put #f, , gFrameW
    Put #f, , gFrameH
    Put #f, , gRotationMode
    Put #f, , Cpu_A
    Put #f, , Cpu_X
    Put #f, , Cpu_Y
    Put #f, , Cpu_SP
    Put #f, , Cpu_PC
    Put #f, , Cpu_Opcode
    Put #f, , Cpu_Operand
    Put #f, , Cpu_N
    Put #f, , Cpu_V
    Put #f, , Cpu_B
    Put #f, , Cpu_D
    Put #f, , Cpu_I
    Put #f, , Cpu_Z
    Put #f, , Cpu_C
    Put #f, , Cpu_IRQActive
    St_PutBytes f, gRam, 65536
    St_PutLongs f, gLastFrameDib, 16320
    Cart_StatePut f
    Mikie_StatePut f
    Suzy_StatePut f
    Eeprom_StatePut f
    Close #f
    Lnx_StateSave = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    gLastError = "Save state failed: " & Err.Description
    Lnx_StateSave = False
End Function

'================================================
' Lnx_StateLoad
'================================================
Public Function Lnx_StateLoad(ByVal sPath As String, ByRef sErr As String) As Boolean
    Dim f      As Long
    Dim sMagic As String * 8
    Dim lVer   As Long
    Dim lCrc   As Long
    On Error GoTo Fail
    sErr = ""
    If Not gCartLoaded Then
        sErr = "No cartridge loaded."
        Exit Function
    End If
    If Not FileExistsL(sPath) Then
        sErr = "Save state not found."
        Exit Function
    End If
    f = FreeFile
    Open sPath For Binary Access Read As #f
    Get #f, , sMagic
    Get #f, , lVer
    Get #f, , lCrc
    If sMagic <> STATE_MAGIC Then
        Close #f
        sErr = "Not a LNXEmuVB6 save state."
        Exit Function
    End If
    If lVer <> STATE_VERSION Then
        Close #f
        sErr = "Unsupported save-state version."
        Exit Function
    End If
    If lCrc <> gCartCrc Then
        Close #f
        sErr = "Save state belongs to a different cartridge."
        Exit Function
    End If
    Get #f, , gFrameCount
    Get #f, , gSystemCycleCount
    Get #f, , gLastRunCycleCount
    Get #f, , gNextTimerEvent
    Get #f, , gCPUWakeupTime
    Get #f, , gIRQEntryCycle
    Get #f, , gCPUBootAddress
    Get #f, , gSystemIRQ
    Get #f, , gSystemNMI
    Get #f, , gSystemCPUSleep
    Get #f, , gSystemCPUSleep_Saved
    Get #f, , gSystemHalt
    Get #f, , gScreenUpdateRequired
    Get #f, , gMemMapValue
    Get #f, , gCartRotation
    Get #f, , gFrameReady
    Get #f, , gFrameW
    Get #f, , gFrameH
    Get #f, , gRotationMode
    Get #f, , Cpu_A
    Get #f, , Cpu_X
    Get #f, , Cpu_Y
    Get #f, , Cpu_SP
    Get #f, , Cpu_PC
    Get #f, , Cpu_Opcode
    Get #f, , Cpu_Operand
    Get #f, , Cpu_N
    Get #f, , Cpu_V
    Get #f, , Cpu_B
    Get #f, , Cpu_D
    Get #f, , Cpu_I
    Get #f, , Cpu_Z
    Get #f, , Cpu_C
    Get #f, , Cpu_IRQActive
    gLastError = "load:ram"
    If St_GetBytesFixed(f, gRam) < 0 Then GoTo Fail
    gLastError = "load:frames"
    St_GetLongs f, gLastFrameDib
    gLastError = "load:cart"
    Cart_StateGet f
    gLastError = "load:mikie"
    Mikie_StateGet f
    gLastError = "load:suzy"
    Suzy_StateGet f
    gLastError = "load:eeprom"
    Eeprom_StateGet f
    Close #f
    gScreenUpdateRequired = False
    Emu_RebaseCycleTimes
    Lnx_StateLoad = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    sErr = "Save-state load failed (" & CStr(Err.Number) & "): " & Err.Description
    Lnx_StateLoad = False
End Function
