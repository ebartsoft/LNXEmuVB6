Attribute VB_Name = "modLnxCart"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxCart
' Purpose: Lynx cartridge interface, banked ROM and serial shift register.
' Supports standard 64-byte LYNX headers and raw headerless images
' (128/256/512 KiB and other power-of-two sizes).
' ============================================================================

Public gCartCounter      As Long
Public gCartShifter      As Long
Public gCartAddrData     As Boolean
Public gCartStrobe       As Boolean
Public gCartWriteEnable0 As Boolean
Public gCartWriteEnable1 As Boolean
Public gCartIsRam        As Boolean
Public gCartHeaderLess   As Long
Public gCartAudin        As Boolean
Public gCartEepromType   As Long
Public gCartCrc          As Long
Private mBank0()         As Byte
Private mBank1()         As Byte
Private mBank0A()        As Byte
Private mBank1A()        As Byte
Private mMask0           As Long
Private mMask1           As Long
Private mShift0          As Long
Private mShift1          As Long
Private mShiftMul0       As Long
Private mShiftMul1       As Long
Private mCountMask0      As Long
Private mCountMask1      As Long
Private mBank            As Long
Private mLastStrobe      As Long
Private mLoaded          As Boolean
Private mSramDirty       As Boolean

'================================================
' Cart_Reset
'================================================
Public Sub Cart_Reset()
    gCartCounter = 0
    gCartShifter = 0
    gCartAddrData = False
    gCartStrobe = False
End Sub

'================================================
' Cart_Load
' Loads an unpacked cartridge image. sDisplayName is used for raw images
' that do not carry a LYNX header.
'================================================
Public Function Cart_Load(ByRef aData() As Byte, ByVal lSize As Long, ByVal sDisplayName As String, ByRef sErr As String) As Boolean
    On Error GoTo Fail
    Dim lHeaderSize As Long
    Dim lMagicOk    As Boolean
    Dim lBank0Pages As Long
    Dim lBank1Pages As Long
    Dim lRotation   As Long
    Dim lAudin      As Long
    Dim lEeprom     As Long
    Dim lCrc        As Long
    Dim lCartSize   As Long
    Dim lBank0Size  As Long
    Dim lBank1Size  As Long
    Dim i           As Long
    Dim lPos        As Long
    sErr = ""
    mLoaded = False
    gCartLoaded = False
    lHeaderSize = 0
    lCrc = Crc32Buffer(aData, 0, lSize)
    gCartCrc = lCrc
    gRomCrc32 = lCrc
    gCartTitle = sDisplayName
    gCartManufacturer = ""
    gCartRotation = CART_NO_ROTATE
    gCartAudin = False
    gCartEepromType = 0
    lMagicOk = False
    If lSize >= 64 Then
        If aData(0) = Asc("L") And aData(1) = Asc("Y") And aData(2) = Asc("N") And aData(3) = Asc("X") Then
            lBank0Pages = CLng(aData(4)) + CLng(aData(5)) * &H100&
            lBank1Pages = CLng(aData(6)) + CLng(aData(7)) * &H100&
            If CLng(aData(8)) + CLng(aData(9)) * &H100& = 1 Then
                lMagicOk = True
                lHeaderSize = 64
                lRotation = aData(58) And &HFF&
                lAudin = aData(59) And &HFF&
                lEeprom = aData(60) And &HFF&
                gCartTitle = AsciiZ(aData, 10, 32)
                gCartManufacturer = AsciiZ(aData, 42, 16)
                If Len(Trim$(gCartTitle)) = 0 Then gCartTitle = sDisplayName
                If lRotation <> CART_ROTATE_LEFT And lRotation <> CART_ROTATE_RIGHT Then lRotation = CART_NO_ROTATE
                gCartRotation = lRotation
                gCartAudin = ((lAudin And 1) <> 0)
                gCartEepromType = lEeprom
            End If
        End If
    End If
    If Not lMagicOk Then
        If lSize < 1024 Then
            sErr = "Cartridge image is too small."
            Exit Function
        End If
        If lSize < 65536 Then
            lBank0Pages = &H100&
        Else
            lBank0Pages = lSize \ 256
        End If
        lBank1Pages = 0
        lHeaderSize = 0
        gCartTitle = Left$(sDisplayName, 40)
        gCartManufacturer = "RAW image"
        lCartSize = lSize
    Else
        lCartSize = lSize - 64
    End If
    Select Case lBank0Pages
        Case &H100&: mMask0 = &HFFFF&: mShift0 = 8: mCountMask0 = &HFF&
        Case &H200&: mMask0 = &H1FFFF&: mShift0 = 9: mCountMask0 = &H1FF&
        Case &H400&: mMask0 = &H3FFFF&: mShift0 = 10: mCountMask0 = &H3FF&
        Case &H800&: mMask0 = &H7FFFF&: mShift0 = 11: mCountMask0 = &H7FF&
        Case &H1000&: mMask0 = &HFFFFF&: mShift0 = 12: mCountMask0 = &HFFF&
        Case 0
            sErr = "Cartridge bank 0 is empty."
            Exit Function
        Case Else
            sErr = "Unsupported cartridge bank 0 size: " & CStr(lBank0Pages)
            Exit Function
    End Select
    mCountMask0 = mCountMask0 And &H7FF&
    Select Case lBank1Pages
        Case 0
            mMask1 = 0: mShift1 = 0: mCountMask1 = 0
        Case &H100&: mMask1 = &HFFFF&: mShift1 = 8: mCountMask1 = &HFF&
        Case &H200&: mMask1 = &H1FFFF&: mShift1 = 9: mCountMask1 = &H1FF&
        Case &H400&: mMask1 = &H3FFFF&: mShift1 = 10: mCountMask1 = &H3FF&
        Case &H800&: mMask1 = &H7FFFF&: mShift1 = 11: mCountMask1 = &H7FF&
        Case &H1000&: mMask1 = &HFFFFF&: mShift1 = 12: mCountMask1 = &HFFF&
        Case Else
            sErr = "Unsupported cartridge bank 1 size: " & CStr(lBank1Pages)
            Exit Function
    End Select
    ReDim mBank0(0 To mMask0)
    ReDim mBank0A(0 To mMask0)
    mBank0A = mBank0
    For i = 0 To mMask0
        mBank0(i) = &HFF&
    Next i
    lBank0Size = lCartSize
    If lBank0Size > mMask0 + 1 Then lBank0Size = mMask0 + 1
    If lBank0Size > 0 Then
        lPos = lHeaderSize
        For i = 0 To lBank0Size - 1
            mBank0(i) = aData(lPos + i)
        Next i
    End If
    If lBank1Pages = 0 Then
        mMask1 = &HFFFF&
        mShift1 = 8
        mCountMask1 = &HFF&
        ReDim mBank1(0 To mMask1)
        For i = 0 To mMask1
            mBank1(i) = &HFF&
        Next i
        gCartWriteEnable1 = True
        gCartIsRam = True
    Else
        ReDim mBank1(0 To mMask1)
        For i = 0 To mMask1
            mBank1(i) = &HFF&
        Next i
        lBank1Size = lCartSize - lBank0Size
        If lBank1Size > mMask1 + 1 Then lBank1Size = mMask1 + 1
        If lBank1Size > 0 Then
            lPos = lHeaderSize + lBank0Size
            For i = 0 To lBank1Size - 1
                mBank1(i) = aData(lPos + i)
            Next i
        End If
        gCartWriteEnable1 = False
        gCartIsRam = False
    End If
    mShiftMul0 = CLng(2 ^ mShift0)
    mShiftMul1 = CLng(2 ^ mShift1)
    ReDim mBank1A(0 To mMask1)
    For i = 0 To mMask1
        mBank1A(i) = &HFF&
    Next i
    gCartWriteEnable0 = False
    mBank = 0
    mLastStrobe = 0
    gCartHeaderLess = 0
    If lSize >= 512 Then
        gCartHeaderLess = 512
        For i = 0 To 511
            If mBank0(i And mMask0) <> 0 Then
                If i < 410 Then
                    gCartHeaderLess = 0
                Else
                    gCartHeaderLess = 410
                End If
                Exit For
            End If
        Next i
    End If
    Cart_Reset
    gCPUBootAddress = 0
    mLoaded = True
    gCartLoaded = True
    Cart_ApplyDatabaseDefaults lCrc
    Cart_Load = True
    Exit Function
Fail:
    sErr = "Cartridge load failed: " & Err.Description
    mLoaded = False
    gCartLoaded = False
    Cart_Load = False
End Function

'================================================
' AsciiZ
'================================================
Private Function AsciiZ(ByRef aData() As Byte, ByVal lStart As Long, ByVal lLen As Long) As String
    Dim i As Long
    Dim v As Long
    Dim s As String
    s = ""
    For i = 0 To lLen - 1
        v = aData(lStart + i)
        If v = 0 Then Exit For
        If v >= 32 And v < 127 Then
            s = s & Chr$(v)
        Else
            s = s & " "
        End If
    Next i
    AsciiZ = Trim$(s)
End Function

'================================================
' Cart_ApplyDatabaseDefaults
' Known commercial rotation / EEPROM defaults for raw headerless dumps.
' Values use the Handy CCart conventions (1 = left, 2 = right).
'================================================
Private Sub Cart_ApplyDatabaseDefaults(ByVal lCrc As Long)
    Dim lCount        As Long
    Dim i             As Long
    Dim aCrc(0 To 15) As Long
    Dim aRot(0 To 15) As Long
    lCount = 0
    aCrc(lCount) = &HA53649F1: aRot(lCount) = CART_ROTATE_RIGHT: lCount = lCount + 1
    aCrc(lCount) = &H7F0EC7AD: aRot(lCount) = CART_ROTATE_RIGHT: lCount = lCount + 1
    aCrc(lCount) = &H006FD398: aRot(lCount) = CART_ROTATE_LEFT: lCount = lCount + 1
    aCrc(lCount) = &HBCD10C3A: aRot(lCount) = CART_ROTATE_LEFT: lCount = lCount + 1
    For i = 0 To lCount - 1
        If lCrc = aCrc(i) Then gCartRotation = aRot(i)
    Next i
End Sub

'================================================
' Cart_AddressStrobe
'================================================
Public Sub Cart_AddressStrobe(ByVal bStrobe As Boolean)
    gCartStrobe = bStrobe
    If gCartStrobe Then gCartCounter = 0
    If gCartStrobe And (mLastStrobe = 0) Then
        gCartShifter = ((gCartShifter * 2) + IIfB(gCartAddrData, 1, 0)) And &HFF&
    End If
    If gCartStrobe Then
        mLastStrobe = 1
    Else
        mLastStrobe = 0
    End If
End Sub

'================================================
' IIfB
'================================================
Private Function IIfB(ByVal cond As Boolean, ByVal a As Long, ByVal b As Long) As Long
    If cond Then
        IIfB = a
    Else
        IIfB = b
    End If
End Function

'================================================
' Cart_Peek0
'================================================
Public Function Cart_Peek0() As Long
    Dim addr As Long
    If mMask0 = 0 Then
        Cart_Peek0 = &HFF&
    Else
        addr = ((gCartShifter * mShiftMul0) + (gCartCounter And mCountMask0)) And mMask0
        Cart_Peek0 = mBank0(addr)
    End If
    Cart_BumpCounter
End Function

'================================================
' Cart_Peek0A
'================================================
Public Function Cart_Peek0A() As Long
    Dim addr As Long
    If mMask0 = 0 Then
        Cart_Peek0A = &HFF&
    Else
        addr = ((gCartShifter * mShiftMul0) + (gCartCounter And mCountMask0)) And mMask0
        Cart_Peek0A = mBank0A(addr)
    End If
    Cart_BumpCounter
End Function

'================================================
' Cart_Peek1
'================================================
Public Function Cart_Peek1() As Long
    Dim addr As Long
    If mMask1 = 0 Then
        Cart_Peek1 = &HFF&
    Else
        addr = ((gCartShifter * mShiftMul1) + (gCartCounter And mCountMask1)) And mMask1
        Cart_Peek1 = mBank1(addr)
    End If
    Cart_BumpCounter
End Function

'================================================
' Cart_Peek1A
'================================================
Public Function Cart_Peek1A() As Long
    Dim addr As Long
    If mMask1 = 0 Then
        Cart_Peek1A = &HFF&
    Else
        addr = ((gCartShifter * mShiftMul1) + (gCartCounter And mCountMask1)) And mMask1
        Cart_Peek1A = mBank1A(addr)
    End If
    Cart_BumpCounter
End Function

'================================================
' Cart_Poke0
'================================================
Public Sub Cart_Poke0(ByVal value As Long)
    Dim addr As Long
    If gCartWriteEnable0 And mMask0 <> 0 Then
        addr = ((gCartShifter * mShiftMul0) + (gCartCounter And mCountMask0)) And mMask0
        mBank0(addr) = CByte(value And &HFF&)
    End If
    Cart_BumpCounter
End Sub

'================================================
' Cart_Poke0A
'================================================
Public Sub Cart_Poke0A(ByVal value As Long)
    Dim addr As Long
    If gCartWriteEnable0 And mMask0 <> 0 Then
        addr = ((gCartShifter * mShiftMul0) + (gCartCounter And mCountMask0)) And mMask0
        mBank0A(addr) = CByte(value And &HFF&)
    End If
    Cart_BumpCounter
End Sub

'================================================
' Cart_Poke1
'================================================
Public Sub Cart_Poke1(ByVal value As Long)
    Dim addr As Long
    If gCartWriteEnable1 And mMask1 <> 0 Then
        addr = ((gCartShifter * mShiftMul1) + (gCartCounter And mCountMask1)) And mMask1
        mBank1(addr) = CByte(value And &HFF&)
        If gCartIsRam And addr < 65536 Then mSramDirty = True
    End If
    Cart_BumpCounter
End Sub

'================================================
' Cart_Poke1A
'================================================
Public Sub Cart_Poke1A(ByVal value As Long)
    Dim addr As Long
    If gCartWriteEnable1 And mMask1 <> 0 Then
        addr = ((gCartShifter * mShiftMul1) + (gCartCounter And mCountMask1)) And mMask1
        mBank1A(addr) = CByte(value And &HFF&)
    End If
    Cart_BumpCounter
End Sub

'================================================
' Cart_BumpCounter
'================================================
Private Sub Cart_BumpCounter()
    If Not gCartStrobe Then
        gCartCounter = (gCartCounter + 1) And &H7FF&
    End If
End Sub

'================================================
' Cart_StatePut
'================================================
Public Sub Cart_StatePut(ByVal f As Long)
    Put #f, , gCartCounter
    Put #f, , gCartShifter
    Put #f, , gCartAddrData
    Put #f, , gCartStrobe
    Put #f, , gCartWriteEnable0
    Put #f, , gCartWriteEnable1
    Put #f, , gCartIsRam
    Put #f, , gCartHeaderLess
    Put #f, , gCartAudin
    Put #f, , gCartEepromType
    Put #f, , gCartCrc
    Put #f, , mMask0
    Put #f, , mMask1
    Put #f, , mShift0
    Put #f, , mShift1
    Put #f, , mCountMask0
    Put #f, , mCountMask1
    Put #f, , mBank
    Put #f, , mLastStrobe
    Put #f, , mLoaded
    Put #f, , mSramDirty
    St_PutBytes f, mBank0, UBound(mBank0) - LBound(mBank0) + 1
    St_PutBytes f, mBank1, UBound(mBank1) - LBound(mBank1) + 1
    St_PutBytes f, mBank0A, UBound(mBank0A) - LBound(mBank0A) + 1
    St_PutBytes f, mBank1A, UBound(mBank1A) - LBound(mBank1A) + 1
End Sub

'================================================
' Cart_StateGet
'================================================
Public Function Cart_StateGet(ByVal f As Long) As Boolean
    Get #f, , gCartCounter
    Get #f, , gCartShifter
    Get #f, , gCartAddrData
    Get #f, , gCartStrobe
    Get #f, , gCartWriteEnable0
    Get #f, , gCartWriteEnable1
    Get #f, , gCartIsRam
    Get #f, , gCartHeaderLess
    Get #f, , gCartAudin
    Get #f, , gCartEepromType
    Get #f, , gCartCrc
    Get #f, , mMask0
    Get #f, , mMask1
    Get #f, , mShift0
    Get #f, , mShift1
    mShiftMul0 = CLng(2 ^ mShift0)
    mShiftMul1 = CLng(2 ^ mShift1)
    Get #f, , mCountMask0
    Get #f, , mCountMask1
    Get #f, , mBank
    Get #f, , mLastStrobe
    Get #f, , mLoaded
    Get #f, , mSramDirty
    St_GetBytes f, mBank0
    St_GetBytes f, mBank1
    St_GetBytes f, mBank0A
    St_GetBytes f, mBank1A
    Cart_StateGet = True
End Function
