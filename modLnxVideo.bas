Attribute VB_Name = "modLnxVideo"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxVideo
' Purpose: Lynx 4-bpp framebuffer capture, palette expansion, rotation and
'          headless image output.
' Capture decodes two pixels per framebuffer byte and writes packed 32-bit DIB
' pixels directly in one pass, with rotation-specialized inner loops.
' ============================================================================

Public gFrameW                As Long
Public gFrameH                As Long
Public gRotationMode          As Long
Private mPalDib(0 To 15)      As Long
Private mPalFallback(0 To 15) As Long

'================================================
' Video_EffectiveRotation
'================================================
Public Function Video_EffectiveRotation() As Long
    If gRotationMode < 0 Then
        Video_EffectiveRotation = gCartRotation And 3
    Else
        Video_EffectiveRotation = gRotationMode And 3
    End If
End Function

'================================================
' Video_LoadRowPalette
'================================================
Private Sub Video_LoadRowPalette(ByVal row As Long, ByVal palRows As Long)
    Dim i   As Long
    Dim idx As Long
    If row < palRows Then
        idx = row * 16
        For i = 0 To 15
            mPalDib(i) = gLinePalDib(idx + i)
        Next i
    Else
        For i = 0 To 15
            mPalDib(i) = mPalFallback(i)
        Next i
    End If
End Sub

'================================================
' Video_CaptureFrameFromRam
'================================================
Public Sub Video_CaptureFrameFromRam()
#If EMU_DEBUG Then
    Dim tProf0 As Double
    tProf0 = ProfNow()
#End If
    Dim flip    As Boolean
    Dim rot     As Long
    Dim row     As Long
    Dim k       As Long
    Dim rowBase As Long
    Dim di0     As Long
    Dim di1     As Long
    Dim off     As Long
    Dim b       As Long
    Dim p0      As Long
    Dim p1      As Long
    Dim i       As Long
    Dim r       As Long
    Dim g       As Long
    Dim bl      As Long
    Dim palRows As Long
    For i = 0 To 15
        r = Mikie_PaletteRed(i) * 17
        g = Mikie_PaletteGreen(i) * 17
        bl = Mikie_PaletteBlue(i) * 17
        mPalDib(i) = r * &H10000 + g * &H100& + bl
        mPalFallback(i) = mPalDib(i)
    Next i
    palRows = Mikie_LinePaletteRows()
    flip = Mikie_FrameDisplayFlip()
    rot = Video_EffectiveRotation()
    If rot = 1 Or rot = 2 Then
        gFrameW = HANDY_SCREEN_HEIGHT
        gFrameH = HANDY_SCREEN_WIDTH
    Else
        gFrameW = HANDY_SCREEN_WIDTH
        gFrameH = HANDY_SCREEN_HEIGHT
    End If
    If Not flip Then
        Select Case rot
            Case 1
                For row = 0 To HANDY_SCREEN_HEIGHT - 1
                    Video_LoadRowPalette row, palRows
                    rowBase = (row + 1) * 80
                    di0 = 16218 + row
                    di1 = 16116 + row
                    For k = 0 To 79
                        b = gFrameRam(rowBase + k)
                        p0 = (b \ 16) And &HF&
                        p1 = b And &HF&
                        gLastFrameDib(di0) = mPalDib(p0)
                        gLastFrameDib(di1) = mPalDib(p1)
                        di0 = di0 - 204
                        di1 = di1 - 204
                    Next k
                Next row
            Case 2
                For row = 0 To HANDY_SCREEN_HEIGHT - 1
                    Video_LoadRowPalette row, palRows
                    rowBase = (row + 1) * 80
                    off = 101 - row
                    di0 = off
                    di1 = off + 102
                    For k = 0 To 79
                        b = gFrameRam(rowBase + k)
                        p0 = (b \ 16) And &HF&
                        p1 = b And &HF&
                        gLastFrameDib(di0) = mPalDib(p0)
                        gLastFrameDib(di1) = mPalDib(p1)
                        di0 = di0 + 204
                        di1 = di1 + 204
                    Next k
                Next row
            Case Else
                di0 = 0
                For row = 0 To HANDY_SCREEN_HEIGHT - 1
                    Video_LoadRowPalette row, palRows
                    rowBase = (row + 1) * 80
                    For k = 0 To 79
                        b = gFrameRam(rowBase + k)
                        p0 = (b \ 16) And &HF&
                        p1 = b And &HF&
                        gLastFrameDib(di0) = mPalDib(p0)
                        gLastFrameDib(di0 + 1) = mPalDib(p1)
                        di0 = di0 + 2
                    Next k
                Next row
        End Select
    Else
        Select Case rot
            Case 1
                For row = 0 To HANDY_SCREEN_HEIGHT - 1
                    Video_LoadRowPalette row, palRows
                    rowBase = (row + 1) * 80
                    di0 = 16218 + row
                    di1 = 16116 + row
                    For k = 0 To 79
                        b = gFrameRam(rowBase + 3 - k)
                        p0 = b And &HF&
                        p1 = (b \ 16) And &HF&
                        gLastFrameDib(di0) = mPalDib(p0)
                        gLastFrameDib(di1) = mPalDib(p1)
                        di0 = di0 - 204
                        di1 = di1 - 204
                    Next k
                Next row
            Case 2
                For row = 0 To HANDY_SCREEN_HEIGHT - 1
                    Video_LoadRowPalette row, palRows
                    rowBase = (row + 1) * 80
                    off = 101 - row
                    di0 = off
                    di1 = off + 102
                    For k = 0 To 79
                        b = gFrameRam(rowBase + 3 - k)
                        p0 = b And &HF&
                        p1 = (b \ 16) And &HF&
                        gLastFrameDib(di0) = mPalDib(p0)
                        gLastFrameDib(di1) = mPalDib(p1)
                        di0 = di0 + 204
                        di1 = di1 + 204
                    Next k
                Next row
            Case Else
                di0 = 0
                For row = 0 To HANDY_SCREEN_HEIGHT - 1
                    Video_LoadRowPalette row, palRows
                    rowBase = (row + 1) * 80
                    For k = 0 To 79
                        b = gFrameRam(rowBase + 3 - k)
                        p0 = b And &HF&
                        p1 = (b \ 16) And &HF&
                        gLastFrameDib(di0) = mPalDib(p0)
                        gLastFrameDib(di0 + 1) = mPalDib(p1)
                        di0 = di0 + 2
                    Next k
                Next row
        End Select
    End If
    gFrameReady = True
#If EMU_DEBUG Then
    gProfVideo = gProfVideo + (ProfNow() - tProf0)
#End If
End Sub

'================================================
' Video_FrameFingerprint
'================================================
Public Function Video_FrameFingerprint() As String
    Dim i      As Long
    Dim h      As Long
    Dim pix    As Long
    Dim v      As Long
    Dim lCount As Long
    h = &H811C9DC5
    lCount = gFrameW * gFrameH
    For i = 0 To lCount - 1
        pix = gLastFrameDib(i)
        v = (pix And &HFF0000&) \ 65536 + (pix And &HFF00&) + (pix And &HFF&) * 65536
        h = h Xor v
        h = ToI32(U32(h) * 16777619#)
    Next i
    Video_FrameFingerprint = Hex32(h)
End Function

'================================================
' Video_NonBlackPixels
'================================================
Public Function Video_NonBlackPixels() As Long
    Dim i      As Long
    Dim n      As Long
    Dim lCount As Long
    lCount = gFrameW * gFrameH
    For i = 0 To lCount - 1
        If gLastFrameDib(i) <> 0 Then n = n + 1
    Next i
    Video_NonBlackPixels = n
End Function

#If EMU_DEBUG Then
'================================================
' Video_SavePpm
'================================================
Public Function Video_SavePpm(ByVal sPath As String) As Boolean
    On Error GoTo Fail
    Dim lFile  As Long
    Dim x      As Long
    Dim y      As Long
    Dim s      As String
    Dim i      As Long
    Dim pix    As Long
    Dim aRow() As Byte
    Dim lCount As Long
    lCount = gFrameW * gFrameH
    If lCount <= 0 Then Exit Function
    lFile = FreeFile
    Open sPath For Binary Access Write As #lFile
    s = "P6" & vbLf & CStr(gFrameW) & " " & CStr(gFrameH) & vbLf & "255" & vbLf
    Put #lFile, , s
    ReDim aRow(0 To gFrameW * 3 - 1)
    For y = 0 To gFrameH - 1
        For x = 0 To gFrameW - 1
            i = y * gFrameW + x
            pix = gLastFrameDib(i)
            aRow(x * 3) = CByte((pix \ 65536) And &HFF&)
            aRow(x * 3 + 1) = CByte((pix \ 256) And &HFF&)
            aRow(x * 3 + 2) = CByte(pix And &HFF&)
        Next x
        Put #lFile, , aRow
    Next y
    Close #lFile
    Video_SavePpm = True
    Exit Function
Fail:
    On Error Resume Next
    Close #lFile
    On Error GoTo 0
    Video_SavePpm = False
End Function

'================================================
' Video_SaveBmp
'================================================
Public Function Video_SaveBmp(ByVal sPath As String) As Boolean
    On Error GoTo Fail
    Dim lFile         As Long
    Dim aHdr(0 To 53) As Byte
    Dim lImageSize    As Long
    Dim lFileSize     As Long
    Dim x             As Long
    Dim y             As Long
    Dim rowBytes      As Long
    Dim padBytes      As Long
    Dim aRow()        As Byte
    Dim i             As Long
    Dim pix           As Long
    lImageSize = gFrameW * gFrameH * 3
    lFileSize = 54 + lImageSize
    aHdr(0) = Asc("B"): aHdr(1) = Asc("M")
    PutDword aHdr, 2, lFileSize
    PutDword aHdr, 10, 54
    PutDword aHdr, 14, 40
    PutDword aHdr, 18, gFrameW
    PutDword aHdr, 22, gFrameH
    aHdr(26) = 1: aHdr(27) = 0
    aHdr(28) = 24: aHdr(29) = 0
    PutDword aHdr, 34, lImageSize
    lFile = FreeFile
    Open sPath For Binary Access Write As #lFile
    Put #lFile, , aHdr
    rowBytes = gFrameW * 3
    padBytes = (4 - (rowBytes And 3)) And 3
    ReDim aRow(0 To rowBytes + padBytes - 1)
    For y = gFrameH - 1 To 0 Step -1
        For x = 0 To gFrameW - 1
            i = y * gFrameW + x
            pix = gLastFrameDib(i)
            aRow(x * 3) = CByte(pix And &HFF&)
            aRow(x * 3 + 1) = CByte((pix \ 256) And &HFF&)
            aRow(x * 3 + 2) = CByte((pix \ 65536) And &HFF&)
        Next x
        Put #lFile, , aRow
    Next y
    Close #lFile
    Video_SaveBmp = True
    Exit Function
Fail:
    On Error Resume Next
    Close #lFile
    On Error GoTo 0
    Video_SaveBmp = False
End Function

'================================================
' PutDword
'================================================
Private Sub PutDword(ByRef a() As Byte, ByVal pos As Long, ByVal v As Long)
    a(pos) = v And &HFF&
    a(pos + 1) = ShrU(v, 8) And &HFF&
    a(pos + 2) = ShrU(v, 16) And &HFF&
    a(pos + 3) = ShrU(v, 24) And &HFF&
End Sub
#End If
