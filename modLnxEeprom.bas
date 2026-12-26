Attribute VB_Name = "modLnxEeprom"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxEeprom
' Purpose: 93C46/93C56/93C66/93C76/93C86 serial EEPROM (3-wire, AUDIN data).
' Modeled on Handy's CEEPROM (zlib licence, Copyright (c) 2004 K. Wilkins).
' ============================================================================

Private Const EE_NONE  As Long = 0
Private Const EE_START As Long = 1
Private Const EE_DATA  As Long = 2
Private Const EE_BUSY  As Long = 3
Private Const EE_WAIT  As Long = 4

Private mType               As Long
Private mAddrMask           As Long
Private mCmdBits            As Long
Private mAddrBits           As Long
Private mDoneMask           As Long
Private mAvailable          As Boolean
Private mIoDir              As Long
Private mIoDat              As Long
Private mCounter            As Long
Private mBusyCount          As Long
Private mState              As Long
Private mReadData           As Long
Private mData               As Long
Private mRomData(0 To 1023) As Long
Private mAddr               As Long
Private mSendBits           As Long
Private mReadOnly           As Boolean
Private mAudinExt           As Boolean
Private mDirty              As Boolean
Private mSavePath           As String

'================================================
' Eeprom_SetType
'================================================
Public Sub Eeprom_SetType(ByVal lType As Long)
    Dim i As Long
    mType = lType
    mAvailable = ((lType And &H7&) <> 0)
    Select Case (lType And &H7&)
        Case 1: mAddrMask = &H7F&: mCmdBits = 10: mAddrBits = 7
        Case 2: mAddrMask = &HFF&: mCmdBits = 12: mAddrBits = 9
        Case 3: mAddrMask = &H1FF&: mCmdBits = 12: mAddrBits = 9
        Case 4: mAddrMask = &H3FF&: mCmdBits = 14: mAddrBits = 11
        Case 5: mAddrMask = &H7FF&: mCmdBits = 14: mAddrBits = 11
        Case Else
            mAddrMask = 0: mCmdBits = 1: mAddrBits = 1
    End Select
    If (lType And &H80&) <> 0 Then
        mDoneMask = &H100&
    Else
        mAddrMask = ShrU(mAddrMask, 1)
        mCmdBits = mCmdBits - 1
        mAddrBits = mAddrBits - 1
        mDoneMask = &H10000
    End If
    For i = 0 To 1023
        mRomData(i) = &HFFFF&
    Next i
    mDirty = False
    mSavePath = ""
    Eeprom_Reset
End Sub

'================================================
' Eeprom_SetSavePath
'================================================
Public Sub Eeprom_SetSavePath(ByVal sPath As String)
    mSavePath = sPath
    If Len(sPath) > 0 And mAvailable Then Eeprom_Load
End Sub

'================================================
' Eeprom_Reset
'================================================
Public Sub Eeprom_Reset()
    mBusyCount = 0
    mState = EE_NONE
    mReadData = 0
    mData = 0
    mAddr = 0
    mSendBits = 0
    mReadOnly = True
    mCounter = 0
    mIoDir = 0
    mIoDat = 0
    mAudinExt = False
End Sub

'================================================
' Eeprom_Available
'================================================
Public Function Eeprom_Available() As Boolean
    Eeprom_Available = mAvailable
End Function

'================================================
' Eeprom_OutputBit
'================================================
Public Function Eeprom_OutputBit() As Boolean
    Eeprom_OutputBit = mAudinExt
End Function

'================================================
' Eeprom_Dirty
'================================================
Public Function Eeprom_Dirty() As Boolean
    Eeprom_Dirty = mDirty
End Function

'================================================
' Eeprom_SizeBytes
'================================================
Private Function Eeprom_SizeBytes() As Long
    Dim n As Long
    n = mAddrMask + 1
    If (mType And &H80&) <> 0 Then
        Eeprom_SizeBytes = n
    Else
        Eeprom_SizeBytes = n * 2
    End If
End Function

'================================================
' Eeprom_ProcessBusy
'================================================
Public Sub Eeprom_ProcessBusy()
    If mState = EE_BUSY Or mState = EE_NONE Then
        If mBusyCount < 2 Then
            mBusyCount = mBusyCount + 1
            mReadData = 0
            mAudinExt = False
        Else
            mReadData = &HFFFF&
            mAudinExt = True
            mState = EE_WAIT
        End If
    End If
End Sub

'================================================
' Eeprom_ProcessCounter
'================================================
Public Sub Eeprom_ProcessCounter(ByVal lCounter As Long)
    Dim lCnt As Long
    If Not mAvailable Then Exit Sub
    lCnt = lCounter And &HFFFF&
    UpdateEeprom lCnt
End Sub

'================================================
' Eeprom_ProcessIO
'================================================
Public Sub Eeprom_ProcessIO(ByVal lIoDir As Long, ByVal lIoDat As Long)
    If Not mAvailable Then Exit Sub
    mIoDat = lIoDat And &HFF&
    mIoDir = lIoDir And &HFF&
End Sub

'================================================
' UpdateEeprom
'================================================
Private Sub UpdateEeprom(ByVal lCnt As Long)
    Dim clkP      As Boolean
    Dim clkN      As Boolean
    Dim cs        As Boolean
    Dim di        As Boolean
    Dim lNewAddr  As Long
    Dim lByteAddr As Long
    clkP = ((mCounter And 2) <> 0)
    mCounter = lCnt And &HFFFF&
    clkN = ((mCounter And 2) <> 0)
    If clkP = clkN Or Not clkN Then Exit Sub
    If (mReadData And (mDoneMask \ 2)) <> 0 Then mAudinExt = True Else mAudinExt = False
    mReadData = (mReadData * 2) And &HFFFF&
    cs = ((lCnt And &H80&) <> 0)
    di = False
    If (mIoDir And &H10&) <> 0 Then di = ((mIoDat And &H10&) <> 0)
    If Not cs Then mState = EE_NONE
    Select Case mState
        Case EE_NONE
            mData = 0
            If cs Then
                If di And ((mIoDir And &H10&) <> 0) Then
                    mAudinExt = False
                    mState = EE_START
                    mData = 0
                    mSendBits = mCmdBits - 1
                ElseIf (mIoDir And &H10&) = 0 Then
                    mState = EE_BUSY
                    mReadData = 0
                    mAudinExt = False
                    mBusyCount = 0
                End If
            End If
        Case EE_START
            mData = (mData * 2) And &HFFFFF
            If di Then mData = mData Or 1
            mSendBits = mSendBits - 1
            If mSendBits > 0 Then Exit Sub
            mState = EE_NONE
            mAddr = mData And mAddrMask
            lNewAddr = ShrU(mData, mAddrBits)
            Select Case lNewAddr
                Case 3
                    If Not mReadOnly Then
                        mRomData(mAddr) = &HFFFF&
                        mDirty = True
                    End If
                Case 2
                    If (mType And &H80&) <> 0 Then
                        If (mAddr And 1) = 0 Then
                            mReadData = mRomData(ShrU(mAddr, 1)) And &HFF&
                        Else
                            mReadData = ShrU(mRomData(ShrU(mAddr, 1)), 8) And &HFF&
                        End If
                    Else
                        mReadData = mRomData(mAddr) And &HFFFF&
                    End If
                    mAudinExt = False
                    mState = EE_WAIT
                Case 1
                    mData = 1
                    mState = EE_DATA
                Case 0
                    If ShrU(mData, mAddrBits - 2) = 0 Then
                        mReadOnly = True
                    ElseIf ShrU(mData, mAddrBits - 2) = 3 Then
                        mReadOnly = False
                    End If
                Case Else
            End Select
        Case EE_DATA
            mData = (mData * 2) And &H1FFFF
            If di Then mData = mData Or 1
            If mData >= mDoneMask Then
                mState = EE_NONE
                If Not mReadOnly Then
                    If (mType And &H80&) <> 0 Then
                        lByteAddr = ShrU(mAddr, 1)
                        If (mAddr And 1) = 0 Then
                            mRomData(lByteAddr) = (mRomData(lByteAddr) And &HFF00&) Or (mData And &HFF&)
                        Else
                            mRomData(lByteAddr) = (mRomData(lByteAddr) And &HFF&) Or ((mData And &HFF&) * 256)
                        End If
                    Else
                        mRomData(mAddr) = mData And &HFFFF&
                    End If
                    mDirty = True
                End If
                mBusyCount = 0
                mReadData = 0
                mAudinExt = False
                mState = EE_WAIT
            End If
        Case EE_WAIT
    End Select
End Sub

'================================================
' Eeprom_Load
'================================================
Public Sub Eeprom_Load()
    Dim lFile  As Long
    Dim lBytes As Long
    Dim i      As Long
    Dim b      As Long
    Dim lWords As Long
    On Error GoTo Done
    If Not mAvailable Or Len(mSavePath) = 0 Then Exit Sub
    If Not FileExistsL(mSavePath) Then Exit Sub
    lFile = FreeFile
    Open mSavePath For Binary Access Read As #lFile
    lBytes = LOF(lFile)
    If lBytes <= 0 Then
        Close #lFile
        Exit Sub
    End If
    If lBytes > 2048 Then lBytes = 2048
    If (mType And &H80&) <> 0 Then
        Dim aBuf() As Byte
        ReDim aBuf(0 To lBytes - 1)
        Get #lFile, 1, aBuf
        lWords = (lBytes + 1) \ 2
        For i = 0 To lWords - 1
            b = aBuf(i * 2)
            If i * 2 + 1 < lBytes Then b = b Or (CLng(aBuf(i * 2 + 1)) * 256)
            mRomData(i) = b And &HFFFF&
        Next i
    Else
        For i = 0 To (lBytes \ 2) - 1
            Get #lFile, , mRomData(i)
        Next i
    End If
    Close #lFile
Done:
    On Error Resume Next
    Close #lFile
    On Error GoTo 0
End Sub

'================================================
' Eeprom_Save
'================================================
Public Function Eeprom_Save() As Boolean
    Dim lFile  As Long
    Dim lBytes As Long
    Dim i      As Long
    Dim aBuf() As Byte
    On Error GoTo Fail
    If Not mAvailable Or Len(mSavePath) = 0 Then Exit Function
    lBytes = Eeprom_SizeBytes()
    lFile = FreeFile
    Open mSavePath For Binary Access Write As #lFile
    If (mType And &H80&) <> 0 Then
        ReDim aBuf(0 To lBytes - 1)
        For i = 0 To lBytes - 1
            If (i And 1) = 0 Then
                aBuf(i) = CByte(mRomData(i \ 2) And &HFF&)
            Else
                aBuf(i) = CByte(ShrU(mRomData(i \ 2), 8) And &HFF&)
            End If
        Next i
        Put #lFile, 1, aBuf
    Else
        For i = 0 To (lBytes \ 2) - 1
            Put #lFile, , mRomData(i)
        Next i
    End If
    Close #lFile
    mDirty = False
    Eeprom_Save = True
    Exit Function
Fail:
    On Error Resume Next
    Close #lFile
    On Error GoTo 0
    Eeprom_Save = False
End Function

'================================================
' Eeprom_StatePut
'================================================
Public Sub Eeprom_StatePut(ByVal f As Long)
    Dim i As Long
    Put #f, , mType
    Put #f, , mAddrMask
    Put #f, , mCmdBits
    Put #f, , mAddrBits
    Put #f, , mDoneMask
    Put #f, , mAvailable
    Put #f, , mIoDir
    Put #f, , mIoDat
    Put #f, , mCounter
    Put #f, , mBusyCount
    Put #f, , mState
    Put #f, , mReadData
    Put #f, , mData
    Put #f, , mAddr
    Put #f, , mSendBits
    Put #f, , mReadOnly
    Put #f, , mAudinExt
    Put #f, , mDirty
    For i = 0 To 1023
        Put #f, , mRomData(i)
    Next i
End Sub

'================================================
' Eeprom_StateGet
'================================================
Public Function Eeprom_StateGet(ByVal f As Long) As Boolean
    Dim i As Long
    Get #f, , mType
    Get #f, , mAddrMask
    Get #f, , mCmdBits
    Get #f, , mAddrBits
    Get #f, , mDoneMask
    Get #f, , mAvailable
    Get #f, , mIoDir
    Get #f, , mIoDat
    Get #f, , mCounter
    Get #f, , mBusyCount
    Get #f, , mState
    Get #f, , mReadData
    Get #f, , mData
    Get #f, , mAddr
    Get #f, , mSendBits
    Get #f, , mReadOnly
    Get #f, , mAudinExt
    Get #f, , mDirty
    For i = 0 To 1023
        Get #f, , mRomData(i)
    Next i
    Eeprom_StateGet = True
End Function
