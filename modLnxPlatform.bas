Attribute VB_Name = "modLnxPlatform"
Option Explicit

' Emulator-only Win32 declarations not supplied by RetroUI v2 modRetroUI.bas.
Public Type LARGE_INTEGER
    LowPart  As Long
    HighPart As Long
End Type

Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As LARGE_INTEGER) As Long
Public Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As LARGE_INTEGER) As Long

#If RETROUI_SHELL = 0 Then
'================================================
' PathDirExists
' Canonical RetroUI v2.0.0 declares PathDirExists only inside its shell
' section, while UiFileDialog_Open is compiled in headless builds too.
'================================================
Public Function PathDirExists(ByVal path As String) As Boolean
    PathDirExists = (Len(Dir$(path, vbDirectory)) > 0)
End Function
#End If
