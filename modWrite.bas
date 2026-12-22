Attribute VB_Name = "modWrite"
Option Explicit

'Handles with write access, and the volume locks a write needs (WORKPLAN T3.2). The only place in DiskEditor
'that opens a disk, a volume or the source file for writing. frmMain calls it only for Ctrl+S, after its
'own checks (never for a disk that holds the running Windows, unless T3.4's setting allows it) and after the confirmation (unless the user
'chose "Do not ask again" for this session). DiskReader.WriteChanges does the writing through the handle.

Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_SHARE_READ As Long = &H1
Private Const FILE_SHARE_WRITE As Long = &H2
Private Const OPEN_EXISTING As Long = 3
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const FSCTL_LOCK_VOLUME As Long = &H90018
Private Const FSCTL_DISMOUNT_VOLUME As Long = &H90020
Private Const LOCK_TRIES As Long = 5         'Windows may refuse a lock for a moment while it flushes
Private Const LOCK_WAIT_MS As Long = 200

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function DeviceIoControl Lib "kernel32" (ByVal hDevice As Long, ByVal dwIoControlCode As Long, lpInBuffer As Any, ByVal nInBufferSize As Long, lpOutBuffer As Any, ByVal nOutBufferSize As Long, lpBytesReturned As Long, ByVal lpOverlapped As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

'Opens Path (\\.\PhysicalDriveN, \\?\Volume{...} without the last "\", or a file) for reading and writing.
'Returns the handle, or -1 with ErrorCode set to the Windows error.
Public Function OpenForWrite(ByVal Path As String, ErrorCode As Long) As Long
  Dim h As Long
  h = CreateFileW(StrPtr(Path), (GENERIC_READ Or GENERIC_WRITE), (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0&, OPEN_EXISTING, 0&, 0&)
  If h = INVALID_HANDLE_VALUE Then ErrorCode = Err.LastDllError Else ErrorCode = 0
  OpenForWrite = h
End Function

'Locks the volume of h (opened by OpenForWrite): nothing else can use it until h is closed. Returns 0 or
'the Windows error (5 or 32 while files on it are open).
Public Function LockVolume(ByVal h As Long) As Long
  Dim ret As Long, i As Long
  For i = 1 To LOCK_TRIES
    If DeviceIoControl(h, FSCTL_LOCK_VOLUME, ByVal 0&, 0&, ByVal 0&, 0&, ret, 0&) <> 0 Then
      LockVolume = 0
      Exit Function
    End If
    LockVolume = Err.LastDllError
    If i < LOCK_TRIES Then Sleep LOCK_WAIT_MS
  Next i
End Function

'Dismounts the volume of h: files open on it are lost to the programs that hold them. Returns 0 or the
'Windows error.
Public Function DismountVolume(ByVal h As Long) As Long
  Dim ret As Long
  If DeviceIoControl(h, FSCTL_DISMOUNT_VOLUME, ByVal 0&, 0&, ByVal 0&, 0&, ret, 0&) = 0 Then DismountVolume = Err.LastDllError
End Function

'Closes a handle of OpenForWrite (which also unlocks its volume).
Public Sub CloseWrite(h As Long)
  If (h <> INVALID_HANDLE_VALUE) And (h <> 0) Then Call CloseHandle(h)
  h = INVALID_HANDLE_VALUE
End Sub
