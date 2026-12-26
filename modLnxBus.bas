Attribute VB_Name = "modLnxBus"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxBus
' Purpose: CPU-visible memory map ($FFF9), RAM helpers and boot ROM access.
' Suzy, Mikey and display DMA see linear 64 KiB RAM through Bus_PeekRAM/PokeRAM.
' ============================================================================

Public Const BIOS_CRC32       As Long = &HD973C9D
Public Const BIOS_ORION_CRC32 As Long = &HDD83AD59

'================================================
' Bus_InitMemory
'================================================
Public Sub Bus_InitMemory()
    Dim i As Long
    For i = 0 To 511
        gBios(i) = &H88&
    Next i
    gBios(&H1F8) = &H0
    gBios(&H1F9) = &H80&
    gBios(&H1FA) = &H0
    gBios(&H1FB) = &H30&
    gBios(&H1FC) = &H80&
    gBios(&H1FD) = &HFF&
    gBios(&H1FE) = &H80&
    gBios(&H1FF) = &HFF&
    gBiosValid = False
    Bus_ResetMemory
End Sub

'================================================
' Bus_ResetMemory
' Clears RAM and the $FFF9 map without touching the loaded boot ROM.
'================================================
Public Sub Bus_ResetMemory()
    Dim i As Long
    For i = 0 To 65535
        gRam(i) = &HFF&
    Next i
    gMemMapValue = 0
End Sub

'================================================
' Bus_LoadBios
'================================================
Public Function Bus_LoadBios(ByVal sPath As String, ByRef sErr As String) As Boolean
    Dim aData() As Byte
    sErr = ""
    If Not ReadWholeFile(sPath, aData, sErr) Then Exit Function
    If UBound(aData) - LBound(aData) + 1 <> 512 Then
        sErr = "Boot ROM must be exactly 512 bytes: " & sPath
        Exit Function
    End If
    Bus_LoadBios = Bus_InstallBios(aData)
End Function

'================================================
' Bus_LoadBiosExpected
'================================================
Public Function Bus_LoadBiosExpected(ByVal sPath As String, ByVal lExpectedCrc As Long, ByRef sErr As String) As Boolean
    Dim aData() As Byte
    sErr = ""
    If Not Util_FileExists(sPath) Then
        sErr = "Boot ROM not found: " & sPath
        Exit Function
    End If
    If Not ReadWholeFile(sPath, aData, sErr) Then Exit Function
    If UBound(aData) - LBound(aData) + 1 <> 512 Then
        sErr = "Boot ROM must be exactly 512 bytes: " & sPath
        Exit Function
    End If
    If Crc32Buffer(aData, 0, 512) <> lExpectedCrc Then
        sErr = "Boot ROM CRC mismatch: " & sPath
        Exit Function
    End If
    Bus_LoadBiosExpected = Bus_InstallBios(aData)
End Function

'================================================
' Bus_LoadEmbeddedCleanBios
'================================================
Public Function Bus_LoadEmbeddedCleanBios(ByRef sErr As String) As Boolean
    Dim p As Long
    sErr = ""
    p = Bios_GetEmbeddedCleanPtr()
    If p = 0 Then
        sErr = "Embedded clean boot ROM is unavailable."
        Exit Function
    End If
    Bus_LoadEmbeddedCleanBios = Bus_InstallBiosPtr(p)
End Function

'================================================
' Bus_InstallBios
'================================================
Private Function Bus_InstallBios(ByRef aData() As Byte) As Boolean
    Bus_InstallBios = Bus_InstallBiosPtr(VarPtr(aData(LBound(aData))))
End Function

'================================================
' Bus_InstallBiosPtr
'================================================
Private Function Bus_InstallBiosPtr(ByVal pData As Long) As Boolean
    Bus_InitMemory
    CopyMemory ByVal VarPtr(gBios(0)), ByVal pData, 512
    gBiosValid = True
    Bus_InstallBiosPtr = True
End Function

'================================================
' Bus_BiosCrc
'================================================
Public Function Bus_BiosCrc() As Long
    Bus_BiosCrc = Crc32Buffer(gBios, 0, 512)
End Function

'================================================
' Bus_RomPeek
'================================================
Public Function Bus_RomPeek(ByVal addr As Long) As Long
    Bus_RomPeek = gBios(addr And &H1FF&)
End Function

'================================================
' Bus_RomPoke
'================================================
Public Sub Bus_RomPoke(ByVal addr As Long, ByVal value As Long)
End Sub

'================================================
' Bus_PeekRAM
'================================================
Public Function Bus_PeekRAM(ByVal addr As Long) As Long
    Bus_PeekRAM = gRam(addr And &HFFFF&)
End Function

'================================================
' Bus_PeekRAMW
'================================================
Public Function Bus_PeekRAMW(ByVal addr As Long) As Long
    Dim lo As Long
    Dim hi As Long
    addr = addr And &HFFFF&
    lo = gRam(addr)
    hi = gRam((addr + 1) And &HFFFF&)
    Bus_PeekRAMW = lo Or (hi * &H100&)
End Function

'================================================
' Bus_PokeRAM
'================================================
Public Sub Bus_PokeRAM(ByVal addr As Long, ByVal value As Long)
    gRam(addr And &HFFFF&) = CByte(value And &HFF&)
End Sub

'================================================
' Bus_PeekCPU
'================================================
Public Function Bus_PeekCPU(ByVal addr As Long) As Long
    addr = addr And &HFFFF&
    If gTestMode Then
        Bus_PeekCPU = gRam(addr)
        Exit Function
    End If
    If addr < &HFC00& Then
        Bus_PeekCPU = gRam(addr)
        Exit Function
    End If
    If addr < &HFD00& Then
        If (gMemMapValue And MMAP_SUSIE_DISABLE) = 0 Then
            Bus_PeekCPU = Suzy_Peek(addr)
        Else
            Bus_PeekCPU = gRam(addr)
        End If
    ElseIf addr < &HFE00& Then
        If (gMemMapValue And MMAP_MIKIE_DISABLE) = 0 Then
            Bus_PeekCPU = Mikie_Peek(addr)
        Else
            Bus_PeekCPU = gRam(addr)
        End If
    ElseIf addr = &HFFF8& Then
        Bus_PeekCPU = gRam(addr)
    ElseIf addr = &HFFF9& Then
        Bus_PeekCPU = gMemMapValue And &HF&
    ElseIf addr < &HFFFA& Then
        If (gMemMapValue And MMAP_ROM_DISABLE) = 0 Then
            Bus_PeekCPU = Bus_RomPeek(addr)
        Else
            Bus_PeekCPU = gRam(addr)
        End If
    Else
        If (gMemMapValue And MMAP_VECTORS_DISABLE) = 0 Then
            Bus_PeekCPU = Bus_RomPeek(addr)
        Else
            Bus_PeekCPU = gRam(addr)
        End If
    End If
End Function

'================================================
' Bus_PokeCPU
'================================================
Public Sub Bus_PokeCPU(ByVal addr As Long, ByVal value As Long)
    addr = addr And &HFFFF&
    value = value And &HFF&
    If gTestMode Then
        gRam(addr) = CByte(value)
        Exit Sub
    End If
    If addr < &HFC00& Then
        gRam(addr) = CByte(value)
        Exit Sub
    End If
    If addr < &HFD00& Then
        If (gMemMapValue And MMAP_SUSIE_DISABLE) = 0 Then
            Suzy_Poke addr, value
        Else
            gRam(addr) = CByte(value)
        End If
    ElseIf addr < &HFE00& Then
        If (gMemMapValue And MMAP_MIKIE_DISABLE) = 0 Then
            Mikie_Poke addr, value
        Else
            gRam(addr) = CByte(value)
        End If
    ElseIf addr = &HFFF8& Then
        gRam(addr) = CByte(value)
    ElseIf addr = &HFFF9& Then
        gMemMapValue = value And &HF&
        Cpu_PageModeEnabled = ((value And &H80&) = 0)
    ElseIf addr < &HFFFA& Then
        If (gMemMapValue And MMAP_ROM_DISABLE) = 0 Then
            Bus_RomPoke addr, value
        Else
            gRam(addr) = CByte(value)
        End If
    Else
        If (gMemMapValue And MMAP_VECTORS_DISABLE) = 0 Then
            Bus_RomPoke addr, value
        Else
            gRam(addr) = CByte(value)
        End If
    End If
End Sub
