Attribute VB_Name = "modLnxUtil"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxUtil
' Purpose: Wrap-safe 32-bit helpers, file access and checksums.
' ============================================================================

Private Const TWO32 As Double = 4294967296#
Private Const TWO31 As Double = 2147483648#

Private mCrcTable(0 To 255) As Long
Private mCrcReady           As Boolean
Private mShrPow(1 To 30)    As Long
Private mShrSign(1 To 30)   As Long
Private mShlKeep(1 To 30)   As Long
Private mShiftReady         As Boolean

'================================================
' U32
' Converts a signed VB6 Long bit pattern to its unsigned value in a Double.
'================================================
Public Function U32(ByVal v As Long) As Double
    If v < 0 Then
        U32 = CDbl(v) + TWO32
    Else
        U32 = CDbl(v)
    End If
End Function

'================================================
' ToI32
' Converts an unsigned 32-bit Double (or integer) back to a VB6 Long bit pattern.
'================================================
Public Function ToI32(ByVal d As Double) As Long
    d = Int(d)
    d = d - Int(d / TWO32) * TWO32
    If d < 0# Then d = d + TWO32
    If d >= TWO31 Then d = d - TWO32
    ToI32 = CLng(d)
End Function

'================================================
' Add32
'================================================
Public Function Add32(ByVal a As Long, ByVal b As Long) As Long
    Add32 = ToI32(CDbl(a) + CDbl(b))
End Function

'================================================
' SatAddLong
' Adds non-negative Long values, saturating at Long max instead of overflowing.
'================================================
Public Function SatAddLong(ByVal lValue As Long, ByVal lDelta As Long) As Long
    If lDelta <= 0 Then
        SatAddLong = lValue
    ElseIf lValue > 2147483647 - lDelta Then
        SatAddLong = 2147483647
    Else
        SatAddLong = lValue + lDelta
    End If
End Function

'================================================
' RebaseTime
' Shifts a finite absolute timestamp by an epoch offset, leaving zero and huge sentinels unchanged.
'================================================
Public Function RebaseTime(ByVal dValue As Double, ByVal dOffset As Double) As Double
    If dValue = 0# Then
        RebaseTime = 0#
    ElseIf dValue > -1E+20 And dValue < 1E+20 Then
        RebaseTime = dValue - dOffset
    Else
        RebaseTime = dValue
    End If
End Function

'================================================
' InitShiftTables
'================================================
Private Sub InitShiftTables()
    Dim i As Long
    Dim p As Long
    Dim s As Long
    p = 2
    s = &H40000000
    For i = 1 To 30
        mShrPow(i) = p
        mShrSign(i) = s
        mShlKeep(i) = s - 1
        If i < 30 Then
            p = p * 2
            s = s \ 2
        End If
    Next i
    mShiftReady = True
End Sub

'================================================
' ShrU
' Unsigned logical right shift of a 32-bit value (n >= 0).
'================================================
Public Function ShrU(ByVal v As Long, ByVal n As Long) As Long
    If n <= 0 Then
        ShrU = v
    ElseIf n >= 32 Then
        ShrU = 0
    ElseIf n = 31 Then
        If v < 0 Then
            ShrU = 1
        Else
            ShrU = 0
        End If
    Else
        If Not mShiftReady Then InitShiftTables
        If v < 0 Then
            ShrU = ((v And &H7FFFFFFF&) \ mShrPow(n)) Or mShrSign(n)
        Else
            ShrU = v \ mShrPow(n)
        End If
    End If
End Function

'================================================
' Shl32
' Unsigned 32-bit left shift (bits shifted out are discarded).
'================================================
Public Function Shl32(ByVal v As Long, ByVal n As Long) As Long
    If n <= 0 Then
        Shl32 = v
    ElseIf n >= 32 Then
        Shl32 = 0
    ElseIf n = 31 Then
        If (v And 1) <> 0 Then
            Shl32 = &H80000000
        Else
            Shl32 = 0
        End If
    Else
        If Not mShiftReady Then InitShiftTables
        If (v And mShrSign(n)) <> 0 Then
            Shl32 = ((v And mShlKeep(n)) * mShrPow(n)) Or &H80000000
        Else
            Shl32 = (v And mShlKeep(n)) * mShrPow(n)
        End If
    End If
End Function

'================================================
' Signed8
'================================================
Public Function Signed8(ByVal v As Long) As Long
    v = v And &HFF&
    If v >= &H80& Then
        Signed8 = v - &H100&
    Else
        Signed8 = v
    End If
End Function

'================================================
' Signed16
'================================================
Public Function Signed16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then
        Signed16 = v - &H10000
    Else
        Signed16 = v
    End If
End Function

'================================================
' FileExistsL
'================================================
Public Function FileExistsL(ByVal sPath As String) As Boolean
    On Error GoTo Fail
    If Len(sPath) = 0 Then Exit Function
    FileExistsL = (Len(Dir$(sPath, vbNormal Or vbHidden Or vbSystem Or vbReadOnly)) > 0)
    Exit Function
Fail:
    FileExistsL = False
End Function

'================================================
' ReadWholeFile
'================================================
Public Function ReadWholeFile(ByVal sPath As String, ByRef aData() As Byte, ByRef sErr As String) As Boolean
    On Error GoTo Fail
    Dim lFile As Long
    Dim lSize As Long
    sErr = ""
    If Not FileExistsL(sPath) Then
        sErr = "File not found: " & sPath
        Exit Function
    End If
    lFile = FreeFile
    Open sPath For Binary Access Read As #lFile
    lSize = LOF(lFile)
    If lSize <= 0 Then
        Close #lFile
        sErr = "File is empty: " & sPath
        Exit Function
    End If
    ReDim aData(0 To lSize - 1)
    Get #lFile, 1, aData
    Close #lFile
    ReadWholeFile = True
    Exit Function
Fail:
    sErr = "Unable to read file: " & sPath
    On Error Resume Next
    Close #lFile
    On Error GoTo 0
    ReadWholeFile = False
End Function

'================================================
' WriteWholeFile
'================================================
Public Function WriteWholeFile(ByVal sPath As String, ByRef aData() As Byte, ByVal lCount As Long) As Boolean
    On Error GoTo Fail
    Dim lFile As Long
    lFile = FreeFile
    Open sPath For Binary Access Write As #lFile
    If lCount > 0 Then Put #lFile, 1, aData
    Close #lFile
    WriteWholeFile = True
    Exit Function
Fail:
    On Error Resume Next
    Close #lFile
    On Error GoTo 0
    WriteWholeFile = False
End Function

'================================================
' WriteTextFile
'================================================
Public Function WriteTextFile(ByVal sPath As String, ByVal sText As String) As Boolean
    On Error GoTo Fail
    Dim lFile As Long
    lFile = FreeFile
    Open sPath For Output As #lFile
    Print #lFile, sText;
    Close #lFile
    WriteTextFile = True
    Exit Function
Fail:
    On Error Resume Next
    Close #lFile
    On Error GoTo 0
    WriteTextFile = False
End Function

'================================================
' CrcInit
'================================================
Private Sub CrcInit()
    Dim i As Long
    Dim j As Long
    Dim c As Long
    For i = 0 To 255
        c = i
        For j = 0 To 7
            If (c And 1) <> 0 Then
                c = ShrU(c, 1) Xor &HEDB88320
            Else
                c = ShrU(c, 1)
            End If
        Next j
        mCrcTable(i) = c
    Next i
    mCrcReady = True
End Sub

'================================================
' Crc32Buffer
' Standard reflected CRC-32 (same polynomial as zlib/Handy).
'================================================
Public Function Crc32Buffer(ByRef aData() As Byte, ByVal lStart As Long, ByVal lCount As Long) As Long
    Dim i   As Long
    Dim c   As Long
    Dim idx As Long
    Dim v   As Long
    If Not mCrcReady Then CrcInit
    c = -1
    For i = lStart To lStart + lCount - 1
        v = aData(i) And &HFF&
        idx = (c Xor v) And &HFF&
        c = ShrU(c, 8) Xor mCrcTable(idx)
    Next i
    Crc32Buffer = c Xor -1
End Function

'================================================
' Hex8
'================================================
Public Function Hex8(ByVal v As Long) As String
    Hex8 = Right$("0" & Hex$(v And &HFF&), 2)
End Function

'================================================
' Hex16
'================================================
Public Function Hex16(ByVal v As Long) As String
    Hex16 = Right$("0000" & Hex$(v And &HFFFF&), 4)
End Function

'================================================
' Hex32
'================================================
Public Function Hex32(ByVal v As Long) As String
    Hex32 = Right$("00000000" & Hex$(v), 8)
End Function

'================================================
' ProfNow
'================================================
Public Function ProfNow() As Double
    Dim li As LARGE_INTEGER
    Dim lf As LARGE_INTEGER
    QueryPerformanceCounter li
    QueryPerformanceFrequency lf
    If lf.LowPart <> 0 Then
        ProfNow = U32(li.LowPart) / U32(lf.LowPart)
    Else
        ProfNow = 0#
    End If
End Function

'================================================
' Util_FileExists
'================================================
Public Function Util_FileExists(ByVal sPath As String) As Boolean
    Util_FileExists = FileExistsL(sPath)
End Function

'================================================
' Util_DirExists
'================================================
Public Function Util_DirExists(ByVal sPath As String) As Boolean
    On Error GoTo Fail
    If Len(sPath) = 0 Then Exit Function
    If (GetAttr(sPath) And vbDirectory) = vbDirectory Then Util_DirExists = True
    Exit Function
Fail:
    Util_DirExists = False
End Function

'================================================
' Util_BaseName
'================================================
Public Function Util_BaseName(ByVal sPath As String) As String
    Dim s As String
    Dim p As Long
    s = sPath
    p = InStrRev(s, "\")
    If p > 0 Then s = Mid$(s, p + 1)
    p = InStrRev(s, "/")
    If p > 0 Then s = Mid$(s, p + 1)
    Util_BaseName = s
End Function

'================================================
' Util_NoExt
'================================================
Public Function Util_NoExt(ByVal sPath As String) As String
    Dim p As Long
    Dim d As Long
    p = InStrRev(sPath, ".")
    d = InStrRev(sPath, "\")
    If p > d And p > 0 Then
        Util_NoExt = Left$(sPath, p - 1)
    Else
        Util_NoExt = sPath
    End If
End Function

'================================================
' Util_DirName
'================================================
Public Function Util_DirName(ByVal sPath As String) As String
    Dim p As Long
    p = InStrRev(sPath, "\")
    If p > 0 Then Util_DirName = Left$(sPath, p - 1) Else Util_DirName = "."
End Function

'================================================
' Util_SafeStem
'================================================
Public Function Util_SafeStem(ByVal s As String) As String
    Dim i As Long
    Dim c As String
    Dim r As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If (c >= "a" And c <= "z") Or (c >= "A" And c <= "Z") Or (c >= "0" And c <= "9") Or c = "_" Or c = "-" Then
            r = r & c
        Else
            r = r & "_"
        End If
    Next i
    If Len(r) = 0 Then r = "cart"
    Util_SafeStem = r
End Function

'================================================
' Util_Flag01
'================================================
Public Function Util_Flag01(ByVal v As Boolean) As String
    If v Then Util_Flag01 = "1" Else Util_Flag01 = "0"
End Function
