Attribute VB_Name = "modSave"
Option Explicit

'Save (WORKPLAN T1.9): a range of the source's bytes (whole sectors, or the selection) to a file the user
'names. That file is the one thing DiskEditor 1.0 writes: it is opened here with CreateFileW and written
'with WriteFile; the source is read through DiskReader, whose handle has GENERIC_READ only.
'  - The file is opened without being cut first (OPEN_ALWAYS) and checked against the source: the file
'    shown here is never written over (DiskReader opens it sharing writes, so Windows would allow it). Only
'    then is it cut to nothing and written.
'  - The save runs in steps like Find: frmMain.RunSave calls SaveStep again and again, and the window stays
'    responsive between the steps. A step reads and writes whole sectors' worth (1 MiB a chunk).
'  - A sector that cannot be read is saved as zeros (DiskReader gives it so) and counted in SaveBadSectors.
'  - A save that is cancelled or fails deletes its file: a part of a range would look like all of it.

Public Const SAVE_BUSY As Long = 0
Public Const SAVE_DONE As Long = 1
Public Const SAVE_FAILED As Long = 2

Public Const SAVE_ERROR_SAME_FILE As Long = -1  'SaveStart: the file named is the source itself

Public SaveBadSectors As Long   'sectors that could not be read in this save (saved as zeros)
Public SaveError As Long        'the Windows error of a save that failed (SAVE_FAILED)

Private Const CHUNK_BYTES As Long = 1048576   'read and written per step; a whole number of sectors

Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_SHARE_READ As Long = &H1
Private Const OPEN_ALWAYS As Long = 4
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const ERROR_HANDLE_EOF As Long = 38

Private Declare Function SV_CreateFileW Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function SV_WriteFile Lib "kernel32" Alias "WriteFile" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function SV_SetEndOfFile Lib "kernel32" Alias "SetEndOfFile" (ByVal hFile As Long) As Long
Private Declare Function SV_CloseHandle Lib "kernel32" Alias "CloseHandle" (ByVal hObject As Long) As Long
Private Declare Function SV_DeleteFileW Lib "kernel32" Alias "DeleteFileW" (ByVal lpFileName As Long) As Long
Private Declare Function SV_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long

Private m_Reader As DiskReader
Private m_Handle As Long        'the file written; 0 = none
Private m_Path As String
Private m_Start As Currency     'the range's first byte
Private m_End As Currency       'the byte after its last
Private m_Pos As Currency       'the next byte to save
Private m_LastBadSector As Currency

'Opens Path for a save of Length bytes from the source's byte Start. Returns 0, SAVE_ERROR_SAME_FILE, or
'the Windows error (nothing was written then).
Public Function SaveStart(Reader As DiskReader, ByVal Start As Currency, ByVal Length As Currency, ByVal Path As String) As Long
  Dim h As Long
  SaveClose False
  SaveBadSectors = 0
  SaveError = 0
  m_LastBadSector = -1
  'Only a file: a device path never comes from the "Save as" dialog, and none is ever opened for writing.
  If (Left$(Path, 4) = "\\.\") Or (Left$(Path, 4) = "\\?\") Then
    SaveStart = 123   'ERROR_INVALID_NAME
    Exit Function
  End If
  h = SV_CreateFileW(StrPtr(Path), GENERIC_WRITE, FILE_SHARE_READ, 0&, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0&)
  If h = INVALID_HANDLE_VALUE Then
    SaveStart = Err.LastDllError
    Exit Function
  End If
  If Reader.IsSameFile(h) Then
    Call SV_CloseHandle(h)
    SaveStart = SAVE_ERROR_SAME_FILE
    Exit Function
  End If
  'A new handle points at the start: cut the file there ("Save as" asked before replacing it).
  If SV_SetEndOfFile(h) = 0 Then
    SaveStart = Err.LastDllError
    Call SV_CloseHandle(h)
    Call SV_DeleteFileW(StrPtr(Path))
    Exit Function
  End If
  Set m_Reader = Reader
  m_Handle = h
  m_Path = Path
  m_Start = Start
  m_End = (Start + Length)
  m_Pos = Start
End Function

'Saves on for about MaxMs milliseconds (at least one chunk). Returns SAVE_DONE (the file is closed),
'SAVE_FAILED (SaveError holds why; the file is deleted), or SAVE_BUSY (call again).
Public Function SaveStep(ByVal MaxMs As Long) As Long
  Dim t0 As Long, ss As Long, sec As Currency, off As Long, want As Long, nSec As Long, got As Long
  Dim buf() As Byte, errs() As Long, k As Long, written As Long
  If m_Handle = 0 Then
    SaveStep = SAVE_FAILED
    Exit Function
  End If
  t0 = SV_GetTickCount()
  Do
    If m_Pos >= m_End Then
      SaveClose False
      SaveStep = SAVE_DONE
      Exit Function
    End If
    ss = m_Reader.SectorSize
    sec = Int(m_Pos / ss)
    off = CLng(m_Pos - (sec * ss))
    'A chunk ends on a sector boundary, so that no sector is read twice (and counted twice when bad).
    want = (CHUNK_BYTES - off)
    If (m_End - m_Pos) < want Then want = CLng(m_End - m_Pos)
    nSec = (((off + want) + (ss - 1)) \ ss)
    got = m_Reader.ReadSectors(sec, nSec, buf, errs)
    If got < nSec Then
      SaveError = ERROR_HANDLE_EOF
      SaveClose True
      SaveStep = SAVE_FAILED
      Exit Function
    End If
    For k = 0 To (got - 1)
      If errs(k) <> 0 Then
        If (sec + k) <> m_LastBadSector Then SaveBadSectors = (SaveBadSectors + 1)
        m_LastBadSector = (sec + k)
      End If
    Next k
    If SV_WriteFile(m_Handle, buf(off), want, written, 0&) = 0 Then
      SaveError = Err.LastDllError
    ElseIf written <> want Then
      SaveError = 112   'ERROR_DISK_FULL
    End If
    If SaveError <> 0 Then
      SaveClose True
      SaveStep = SAVE_FAILED
      Exit Function
    End If
    m_Pos = (m_Pos + want)
  Loop While ((SV_GetTickCount() - t0) < MaxMs)
  SaveStep = SAVE_BUSY
End Function

'Stops a save that runs and deletes its file.
Public Sub SaveCancel()
  SaveClose True
End Sub

'How far the save has come, 0 to 1.
Public Function SaveProgress() As Double
  If m_End > m_Start Then SaveProgress = (CDbl(m_Pos - m_Start) / CDbl(m_End - m_Start))
End Function

'The bytes saved so far.
Public Property Get SaveDone() As Currency
  SaveDone = (m_Pos - m_Start)
End Property

Private Sub SaveClose(ByVal DeleteFile As Boolean)
  If m_Handle <> 0 Then
    Call SV_CloseHandle(m_Handle)
    m_Handle = 0
    If DeleteFile Then Call SV_DeleteFileW(StrPtr(m_Path))
  End If
  Set m_Reader = Nothing
End Sub
