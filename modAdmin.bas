Attribute VB_Name = "modAdmin"
Option Explicit

'Administrator rights (WORKPLAN T1.1): whether DiskEditor runs elevated, and the restart through UAC with the
'"runas" verb. After ../DiskFiller/modAdmin.bas, without its hand-over: DiskEditor has nothing to hand over,
'so the old copy simply closes once the new one has started.

Private Type SHELLEXECUTEINFO
  cbSize As Long
  fMask As Long
  hwnd As Long
  lpVerb As String
  lpFile As String
  lpParameters As String
  lpDirectory As String
  nShow As Long
  hInstApp As Long
  lpIDList As Long
  lpClass As String
  hkeyClass As Long
  dwHotKey As Long
  hIcon As Long
  hProcess As Long
End Type

Private Const SEE_MASK_FLAG_NO_UI As Long = &H400
Private Const SW_SHOWNORMAL As Long = 1
Global Const ERROR_CANCELLED As Long = 1223

Private Declare Function IsUserAnAdmin Lib "shell32" () As Long
Private Declare Function ShellExecuteEx Lib "shell32" Alias "ShellExecuteExA" (lpExecInfo As SHELLEXECUTEINFO) As Long

'True if DiskEditor runs with administrator rights (elevated).
Public Function IsAdmin() As Boolean
  On Error Resume Next
  IsAdmin = (IsUserAnAdmin() <> 0)
  On Error GoTo 0
End Function

'Starts this EXE again as administrator (the UAC prompt) with Args. Returns 0 if it started (the caller then
'closes this copy), ERROR_CANCELLED (1223) if the prompt was refused, or another Windows error.
Public Function RestartAsAdmin(ByVal OwnerWnd As Long, ByVal Args As String) As Long
  Dim sei As SHELLEXECUTEINFO, exe As String
  exe = App.Path
  If Right$(exe, 1) <> "\" Then exe = (exe & "\")
  exe = (exe & App.EXEName & ".exe")
  With sei
    .cbSize = Len(sei)
    .fMask = SEE_MASK_FLAG_NO_UI
    .hwnd = OwnerWnd
    .lpVerb = "runas"
    .lpFile = exe
    .lpParameters = Args
    .nShow = SW_SHOWNORMAL
  End With
  If ShellExecuteEx(sei) = 0 Then
    RestartAsAdmin = Err.LastDllError
    If RestartAsAdmin = 0 Then RestartAsAdmin = ERROR_CANCELLED
  End If
End Function
