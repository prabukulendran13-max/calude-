Attribute VB_Name = "CKWin"
'
' Windows helpers for Cell Kart: keyboard state, a precise clock and a short
' sleep. Kept in their own module so the rest of the game has no Declare lines.
' Not used on a Mac.
'
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As Long, ByRef lpdwProcessId As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Private qpcFreq As Currency

' True while the key is held down.
Public Function KeyDown(ByVal vk As Long) As Boolean
    KeyDown = (GetAsyncKeyState(vk) And &H8000) <> 0
End Function

' True when an Excel window has the keyboard focus.
Public Function Foreground() As Boolean
    Dim pid As Long
    GetWindowThreadProcessId GetForegroundWindow(), pid
    Foreground = (pid = GetCurrentProcessId())
End Function

' Seconds from a high-resolution clock.
Public Function QpcSec() As Double
    Dim c As Currency
    If qpcFreq = 0 Then QueryPerformanceFrequency qpcFreq
    QueryPerformanceCounter c
    QpcSec = CDbl(c) / CDbl(qpcFreq)
End Function

Public Sub Nap(ByVal ms As Long)
    Sleep ms
End Sub
