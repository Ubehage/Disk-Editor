VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DiskReader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Reads whole sectors of a disk, a volume or a file (WORKPLAN T1.1). Its own handle is opened with
'GENERIC_READ and nothing else. Offsets are 64-bit, kept as Currency of whole units (bytes or sectors), as
'../Ubehage-s-Bit-Manipulator/BinaryFileReader.cls does. Reads go through a buffer from VirtualAlloc (page
'aligned, as a disk opened directly needs). A sector that cannot be read is reported with its Windows error
'and given as zeros; it never stops the other sectors.
'Changes (WORKPLAN T3.1) are kept here, in memory, per sector: the bytes as first read (Old) and as they are
'now (Cur). Every read gives the changed bytes, so the view, the Structure panel, Find and Save show them.
'They reach the source only through WriteChanges (T3.2), on a handle with write access the caller opened
'(modWrite.bas) after its checks; this class never opens one.

Public Enum SourceKind
  skDisk = 0
  skVolume = 1
  skFile = 2
End Enum

Private Const GENERIC_READ As Long = &H80000000
Private Const FILE_SHARE_READ As Long = &H1
Private Const FILE_SHARE_WRITE As Long = &H2
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_BEGIN As Long = 0
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const MEM_COMMIT As Long = &H1000
Private Const MEM_RESERVE As Long = &H2000
Private Const MEM_RELEASE As Long = &H8000&
Private Const PAGE_READWRITE As Long = &H4

Private Const IOCTL_DISK_GET_DRIVE_GEOMETRY_EX As Long = &H700A0
Private Const IOCTL_DISK_GET_LENGTH_INFO As Long = &H7405C

Private Const BUFFER_BYTES As Long = 65536   'the most read at once

Private Type BY_HANDLE_FILE_INFORMATION
  dwFileAttributes As Long
  ftCreationLow As Long
  ftCreationHigh As Long
  ftLastAccessLow As Long
  ftLastAccessHigh As Long
  ftLastWriteLow As Long
  ftLastWriteHigh As Long
  dwVolumeSerialNumber As Long
  nFileSizeHigh As Long
  nFileSizeLow As Long
  nNumberOfLinks As Long
  nFileIndexHigh As Long
  nFileIndexLow As Long
End Type

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function SetFilePointerEx Lib "kernel32" (ByVal hFile As Long, ByVal liDistanceToMove As Currency, ByVal lpNewFilePointer As Long, ByVal dwMoveMethod As Long) As Long
Private Declare Function GetFileSizeEx Lib "kernel32" (ByVal hFile As Long, lpFileSize As Currency) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function DeviceIoControl Lib "kernel32" (ByVal hDevice As Long, ByVal dwIoControlCode As Long, lpInBuffer As Any, ByVal nInBufferSize As Long, lpOutBuffer As Any, ByVal nOutBufferSize As Long, lpBytesReturned As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function GetDiskFreeSpaceW Lib "kernel32" (ByVal lpRootPathName As Long, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTotalNumberOfClusters As Long) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function VirtualFree Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal dwFreeType As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, ByVal Source As Long, ByVal Length As Long)
Private Declare Sub ZeroMemory Lib "kernel32" Alias "RtlZeroMemory" (Destination As Any, ByVal Length As Long)
Private Declare Function GetFileInformationByHandle Lib "kernel32" (ByVal hFile As Long, lpFileInformation As BY_HANDLE_FILE_INFORMATION) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function FlushFileBuffers Lib "kernel32" (ByVal hFile As Long) As Long
Private Declare Function RtlCompareMemory Lib "ntdll" (ByVal Source1 As Long, ByVal Source2 As Long, ByVal Length As Long) As Long

'A changed sector, and one step of the changes (for Undo and Redo).
Private Type EDIT_SECTOR
  Sector As Currency
  Old() As Byte                   'as read when it was first changed
  Cur() As Byte                   'as it is now
End Type

Private Type EDIT_STEP
  Pos As Currency
  Before() As Byte
  After() As Byte
End Type

Private Const EDIT_MAX_BYTES As Long = 16777216    'the most changed sectors kept: 16 MiB
Private Const UNDO_MAX_BYTES As Long = 67108864    'the most the steps keep; the oldest go first

Private m_Edits() As EDIT_SECTOR  'sorted by Sector
Private m_EditCount As Long
Private m_ChangedBytes As Currency
Private m_Steps() As EDIT_STEP
Private m_StepCount As Long       'steps kept
Private m_StepPos As Long         'steps done (those above it can be redone)
Private m_StepBytes As Currency

Private m_Handle As Long
Private m_Path As String
Private m_Kind As SourceKind
Private m_Size As Currency        'bytes
Private m_SectorSize As Long
Private m_SectorCount As Currency 'whole sectors, plus one for the rest of a file
Private m_Buffer As Long          'VirtualAlloc, BUFFER_BYTES

Private Sub Class_Initialize()
  m_Handle = INVALID_HANDLE_VALUE
End Sub

Private Sub Class_Terminate()
  CloseSource
  If m_Buffer <> 0 Then Call VirtualFree(m_Buffer, 0&, MEM_RELEASE)
  m_Buffer = 0
End Sub

Public Property Get IsOpen() As Boolean
  IsOpen = (m_Handle <> INVALID_HANDLE_VALUE)
End Property

Public Property Get Path() As String
  Path = m_Path
End Property

Public Property Get Kind() As SourceKind
  Kind = m_Kind
End Property

'The size in bytes.
Public Property Get Size() As Currency
  Size = m_Size
End Property

Public Property Get SectorSize() As Long
  SectorSize = m_SectorSize
End Property

'The number of sectors; for a file whose size is not a whole number of sectors, the last one is partly
'past its end (those bytes are given as zeros).
Public Property Get SectorCount() As Currency
  SectorCount = m_SectorCount
End Property

'Opens a disk (\\.\PhysicalDriveN), a volume (\\?\Volume{...}, without the last "\") or a file for reading.
'Returns 0, or the Windows error. A source already open is closed first.
Public Function OpenSource(ByVal SourcePath As String, ByVal SourceType As SourceKind) As Long
  Dim h As Long, e As Long
  CloseSource
  If m_Buffer = 0 Then
    m_Buffer = VirtualAlloc(0&, BUFFER_BYTES, (MEM_COMMIT Or MEM_RESERVE), PAGE_READWRITE)
    If m_Buffer = 0 Then
      OpenSource = Err.LastDllError
      Exit Function
    End If
  End If
  h = CreateFileW(StrPtr(SourcePath), GENERIC_READ, (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0&, OPEN_EXISTING, 0&, 0&)
  If h = INVALID_HANDLE_VALUE Then
    OpenSource = Err.LastDllError
    Exit Function
  End If
  m_Handle = h
  m_Path = SourcePath
  m_Kind = SourceType
  e = ReadSizes()
  If e <> 0 Then
    CloseSource
    OpenSource = e
  End If
End Function

'True when hFile is the file open here (the same volume and file ID, whatever the path): Save (WORKPLAN T1.9)
'must not write over the source it reads. A disk or a volume is never a file a save writes.
Public Function IsSameFile(ByVal hFile As Long) As Boolean
  Dim a As BY_HANDLE_FILE_INFORMATION, b As BY_HANDLE_FILE_INFORMATION
  If (m_Handle = INVALID_HANDLE_VALUE) Or (m_Kind <> skFile) Then Exit Function
  If GetFileInformationByHandle(m_Handle, a) = 0 Then Exit Function
  If GetFileInformationByHandle(hFile, b) = 0 Then Exit Function
  IsSameFile = ((a.dwVolumeSerialNumber = b.dwVolumeSerialNumber) And (a.nFileIndexHigh = b.nFileIndexHigh) And (a.nFileIndexLow = b.nFileIndexLow))
End Function

'A volume cannot be locked while this handle is open on it, even read-only (proved in the VM, run h31g and
'tools/de-lockprobe.ps1): the write closes it for as long as it holds the lock, and opens it again after.
'Everything else stays (the changes, the sizes); reads in between find no handle and read nothing.
Public Sub PauseHandle()
  If m_Handle <> INVALID_HANDLE_VALUE Then Call CloseHandle(m_Handle)
  m_Handle = INVALID_HANDLE_VALUE
End Sub

'Opens the source again after PauseHandle. Returns 0, or the Windows error.
Public Function ResumeHandle() As Long
  Dim h As Long
  If (m_Handle <> INVALID_HANDLE_VALUE) Or (Len(m_Path) = 0) Then Exit Function
  h = CreateFileW(StrPtr(m_Path), GENERIC_READ, (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0&, OPEN_EXISTING, 0&, 0&)
  If h = INVALID_HANDLE_VALUE Then
    ResumeHandle = Err.LastDllError
  Else
    m_Handle = h
  End If
End Function

Public Sub CloseSource()
  DropChanges
  If m_Handle <> INVALID_HANDLE_VALUE Then Call CloseHandle(m_Handle)
  m_Handle = INVALID_HANDLE_VALUE
  m_Path = ""
  m_Size = 0
  m_SectorSize = 0
  m_SectorCount = 0
End Sub

'Size and sector size of the open source. Returns 0 or the Windows error.
Private Function ReadSizes() As Long
  Dim b(0 To 255) As Byte, ret As Long, c As Currency, perCluster As Long, bps As Long, fc As Long, tc As Long
  Select Case m_Kind
    Case skDisk
      If DeviceIoControl(m_Handle, IOCTL_DISK_GET_DRIVE_GEOMETRY_EX, ByVal 0&, 0&, b(0), 256&, ret, 0&) = 0 Then
        ReadSizes = Err.LastDllError
        Exit Function
      End If
      m_SectorSize = GetLong(b, 20)
      m_Size = GetLarge(b, 24)
    Case skVolume
      If DeviceIoControl(m_Handle, IOCTL_DISK_GET_LENGTH_INFO, ByVal 0&, 0&, c, 8&, ret, 0&) = 0 Then
        ReadSizes = Err.LastDllError
        Exit Function
      End If
      m_Size = (c * 10000@)
      If DeviceIoControl(m_Handle, IOCTL_DISK_GET_DRIVE_GEOMETRY_EX, ByVal 0&, 0&, b(0), 256&, ret, 0&) <> 0 Then
        m_SectorSize = GetLong(b, 20)
      ElseIf GetDiskFreeSpaceW(StrPtr(m_Path & "\"), perCluster, bps, fc, tc) <> 0 Then
        m_SectorSize = bps
      End If
    Case Else
      If GetFileSizeEx(m_Handle, c) = 0 Then
        ReadSizes = Err.LastDllError
        Exit Function
      End If
      m_Size = (c * 10000@)
      m_SectorSize = FILE_SECTOR_SIZE
  End Select
  If (m_SectorSize <= 0) Or (m_SectorSize > BUFFER_BYTES) Then m_SectorSize = FILE_SECTOR_SIZE
  m_SectorCount = Int(m_Size / m_SectorSize)
  If (m_Kind = skFile) And ((m_SectorCount * m_SectorSize) < m_Size) Then m_SectorCount = (m_SectorCount + 1)
End Function

'Reads Count sectors from FirstSector into Buffer (sized here to Count * SectorSize). Sectors past the end
'are not read: returns the number of sectors given. SectorErrors(i) is 0 for a sector read, or the Windows
'error of a sector that could not be read (its bytes are zeros).
Public Function ReadSectors(ByVal FirstSector As Currency, ByVal Count As Long, Buffer() As Byte, SectorErrors() As Long) As Long
  Dim perRead As Long, done As Long, n As Long, k As Long, e As Long, fnd As Boolean
  If (m_Handle = INVALID_HANDLE_VALUE) Or (Count <= 0) Or (FirstSector < 0) Then Exit Function
  If FirstSector >= m_SectorCount Then Exit Function
  If (FirstSector + Count) > m_SectorCount Then Count = CLng(m_SectorCount - FirstSector)
  ReDim Buffer(0 To ((Count * m_SectorSize) - 1))
  ReDim SectorErrors(0 To (Count - 1))
  perRead = (BUFFER_BYTES \ m_SectorSize)
  Do While done < Count
    n = (Count - done)
    If n > perRead Then n = perRead
    e = ReadRaw(m_Handle, (FirstSector + done), n, Buffer, (done * m_SectorSize))
    If e <> 0 Then
      'One sector at a time, so that only the bad ones are lost.
      For k = 0 To (n - 1)
        SectorErrors(done + k) = ReadRaw(m_Handle, (FirstSector + done + k), 1, Buffer, ((done + k) * m_SectorSize))
      Next k
    End If
    done = (done + n)
  Loop
  'The changes in memory over what was read (a changed sector was read without error when it was changed).
  k = FindEdit(FirstSector, fnd)
  Do While k < m_EditCount
    If m_Edits(k).Sector >= (FirstSector + Count) Then Exit Do
    n = CLng(m_Edits(k).Sector - FirstSector)
    CopyMemory Buffer(n * m_SectorSize), VarPtr(m_Edits(k).Cur(0)), m_SectorSize
    SectorErrors(n) = 0
    k = (k + 1)
  Loop
  ReadSectors = Count
End Function

'Reads n whole sectors from Sector through the handle h into Buffer at Offset. Returns 0 or the Windows
'error (then those bytes are zeros). A file's last, partial sector is read as far as the file goes.
Private Function ReadRaw(ByVal h As Long, ByVal Sector As Currency, ByVal n As Long, Buffer() As Byte, ByVal Offset As Long) As Long
  Dim want As Long, got As Long, pos As Currency
  want = (n * m_SectorSize)
  pos = (Sector * m_SectorSize)
  If m_Kind = skFile Then
    If (pos + want) > m_Size Then want = CLng(m_Size - pos)
  End If
  If SetFilePointerEx(h, (pos / 10000@), 0&, FILE_BEGIN) = 0 Then
    ReadRaw = Err.LastDllError
  ElseIf ReadFile(h, m_Buffer, want, got, 0&) = 0 Then
    ReadRaw = Err.LastDllError
  ElseIf got < want Then
    ReadRaw = 38   'ERROR_HANDLE_EOF: the source ended early
  End If
  If ReadRaw = 0 Then
    CopyMemory Buffer(Offset), m_Buffer, want
    If want < (n * m_SectorSize) Then ZeroMemory Buffer(Offset + want), ((n * m_SectorSize) - want)
  Else
    ZeroMemory Buffer(Offset), (n * m_SectorSize)
  End If
End Function

'--- Changes in memory (WORKPLAN T3.1) ---

'The index of a sector's change; when there is none, Found is False and the index is where it would go.
Private Function FindEdit(ByVal Sector As Currency, Found As Boolean) As Long
  Dim lo As Long, hi As Long, m As Long
  Found = False
  lo = 0
  hi = (m_EditCount - 1)
  Do While lo <= hi
    m = ((lo + hi) \ 2)
    If m_Edits(m).Sector = Sector Then
      Found = True
      FindEdit = m
      Exit Function
    End If
    If m_Edits(m).Sector < Sector Then lo = (m + 1) Else hi = (m - 1)
  Loop
  FindEdit = lo
End Function

'The sectors changed in memory (each differs from the source in at least one byte), and their bytes that do.
Public Property Get ChangedSectors() As Long
  ChangedSectors = m_EditCount
End Property

Public Property Get ChangedBytes() As Currency
  ChangedBytes = m_ChangedBytes
End Property

Public Property Get CanUndo() As Boolean
  CanUndo = (m_StepPos > 0)
End Property

Public Property Get CanRedo() As Boolean
  CanRedo = (m_StepPos < m_StepCount)
End Property

'The index of a sector's change, -1 = not changed: for the view's marks and the list of changes.
Public Function EditIndex(ByVal Sector As Currency) As Long
  Dim f As Boolean, i As Long
  i = FindEdit(Sector, f)
  If f Then EditIndex = i Else EditIndex = -1
End Function

Public Function EditSector(ByVal Index As Long) As Currency
  EditSector = m_Edits(Index).Sector
End Function

'True when a byte of a changed sector (Offset in the sector) differs from the source.
Public Function ByteChanged(ByVal Index As Long, ByVal Offset As Long) As Boolean
  ByteChanged = (m_Edits(Index).Old(Offset) <> m_Edits(Index).Cur(Offset))
End Function

'A changed sector's bytes: as read (OldBytes) and as they are now (NewBytes).
Public Sub GetEdit(ByVal Index As Long, OldBytes() As Byte, NewBytes() As Byte)
  OldBytes = m_Edits(Index).Old
  NewBytes = m_Edits(Index).Cur
End Sub

'Puts Bytes (all of it) at Pos, in memory, as one step that UndoStep takes back. False with ErrText when
'nothing was changed: past the end, a sector that cannot be read, more than EDIT_MAX_BYTES of sectors.
Public Function ChangeBytes(ByVal Pos As Currency, Bytes() As Byte, ErrText As String) As Boolean
  Dim prev() As Byte
  If Not CurrentBytes(Pos, (UBound(Bytes) + 1), prev, ErrText) Then Exit Function
  If Not ApplyBytes(Pos, Bytes, ErrText) Then Exit Function
  AddStep Pos, prev, Bytes
  ChangeBytes = True
End Function

'Takes back the last step. Pos and Length: the bytes it changed back.
Public Function UndoStep(Pos As Currency, Length As Long, ErrText As String) As Boolean
  If m_StepPos = 0 Then
    ErrText = "Nothing to undo."
    Exit Function
  End If
  If Not ApplyBytes(m_Steps(m_StepPos - 1).Pos, m_Steps(m_StepPos - 1).Before, ErrText) Then Exit Function
  Pos = m_Steps(m_StepPos - 1).Pos
  Length = (UBound(m_Steps(m_StepPos - 1).Before) + 1)
  m_StepPos = (m_StepPos - 1)
  UndoStep = True
End Function

'Does the step taken back last again.
Public Function RedoStep(Pos As Currency, Length As Long, ErrText As String) As Boolean
  If m_StepPos >= m_StepCount Then
    ErrText = "Nothing to redo."
    Exit Function
  End If
  If Not ApplyBytes(m_Steps(m_StepPos).Pos, m_Steps(m_StepPos).After, ErrText) Then Exit Function
  Pos = m_Steps(m_StepPos).Pos
  Length = (UBound(m_Steps(m_StepPos).After) + 1)
  m_StepPos = (m_StepPos + 1)
  RedoStep = True
End Function

'Forgets every change and every step.
Public Sub DropChanges()
  Erase m_Edits
  m_EditCount = 0
  m_ChangedBytes = 0
  ForgetSteps
End Sub

Private Sub ForgetSteps()
  Erase m_Steps
  m_StepCount = 0
  m_StepPos = 0
  m_StepBytes = 0
End Sub

'Length bytes from Pos as they are now (changes included); False with ErrText when they go past the end or
'one of their sectors cannot be read.
Private Function CurrentBytes(ByVal Pos As Currency, ByVal Length As Long, Bytes() As Byte, ErrText As String) As Boolean
  Dim first As Currency, cnt As Long, buf() As Byte, errs() As Long, i As Long
  If (m_Handle = INVALID_HANDLE_VALUE) Or (Length <= 0) Or (Pos < 0) Or ((Pos + Length) > m_Size) Then
    ErrText = "Those bytes lie past the end."
    Exit Function
  End If
  first = Int(Pos / m_SectorSize)
  cnt = (CLng(Int(((Pos + Length) - 1) / m_SectorSize) - first) + 1)
  If ReadSectors(first, cnt, buf, errs) <> cnt Then
    ErrText = "Those bytes lie past the end."
    Exit Function
  End If
  For i = 0 To (cnt - 1)
    If errs(i) <> 0 Then
      ErrText = ("Sector " & NumText(first + i) & " cannot be read, so it cannot be changed: " & ErrorText(errs(i)))
      Exit Function
    End If
  Next i
  ReDim Bytes(0 To (Length - 1))
  CopyMemory Bytes(0), VarPtr(buf(CLng(Pos - (first * m_SectorSize)))), Length
  CurrentBytes = True
End Function

'Puts Bytes at Pos into the changed sectors: a sector gets its change when it has none (its bytes as read
'kept as Old), and loses it when it is back to those bytes.
Private Function ApplyBytes(ByVal Pos As Currency, Bytes() As Byte, ErrText As String) As Boolean
  Dim n As Long, first As Currency, last As Currency, s As Currency, f As Boolean, i As Long, more As Long
  Dim done As Long, off As Long, k As Long, tmp() As Byte, e As Long
  n = (UBound(Bytes) + 1)
  first = Int(Pos / m_SectorSize)
  last = Int(((Pos + n) - 1) / m_SectorSize)
  For s = first To last
    i = FindEdit(s, f)
    If Not f Then more = (more + 1)
  Next s
  If ((CDbl(m_EditCount) + more) * m_SectorSize) > EDIT_MAX_BYTES Then
    ErrText = ("That would keep more than " & NumText(EDIT_MAX_BYTES \ 1048576) & " MiB of changed sectors in memory. Write them (Ctrl+S) or undo some first.")
    Exit Function
  End If
  ReDim tmp(0 To (m_SectorSize - 1))
  s = first
  Do While done < n
    off = CLng((Pos + done) - (s * m_SectorSize))
    k = (m_SectorSize - off)
    If k > (n - done) Then k = (n - done)
    i = FindEdit(s, f)
    If Not f Then
      e = ReadRaw(m_Handle, s, 1, tmp, 0)
      If e <> 0 Then
        ErrText = ("Sector " & NumText(s) & " cannot be read, so it cannot be changed: " & ErrorText(e))
        Exit Function
      End If
      InsertEdit i, s, tmp
    End If
    m_ChangedBytes = (m_ChangedBytes - DiffCount(i))
    CopyMemory m_Edits(i).Cur(off), VarPtr(Bytes(done)), k
    e = DiffCount(i)
    If e = 0 Then RemoveEdit i Else m_ChangedBytes = (m_ChangedBytes + e)
    done = (done + k)
    s = (s + 1)
  Loop
  ApplyBytes = True
End Function

'The bytes of a changed sector that differ from its bytes as read.
Private Function DiffCount(ByVal Index As Long) As Long
  Dim j As Long, c As Long
  If RtlCompareMemory(VarPtr(m_Edits(Index).Old(0)), VarPtr(m_Edits(Index).Cur(0)), m_SectorSize) = m_SectorSize Then Exit Function
  For j = 0 To (m_SectorSize - 1)
    If m_Edits(Index).Old(j) <> m_Edits(Index).Cur(j) Then c = (c + 1)
  Next j
  DiffCount = c
End Function

Private Sub InsertEdit(ByVal Index As Long, ByVal Sector As Currency, Bytes() As Byte)
  Dim j As Long
  If m_EditCount = 0 Then
    ReDim m_Edits(0 To 63)
  ElseIf m_EditCount > UBound(m_Edits) Then
    ReDim Preserve m_Edits(0 To (((UBound(m_Edits) + 1) * 2) - 1))
  End If
  For j = m_EditCount To (Index + 1) Step -1
    m_Edits(j) = m_Edits(j - 1)
  Next j
  m_Edits(Index).Sector = Sector
  m_Edits(Index).Old = Bytes
  m_Edits(Index).Cur = Bytes
  m_EditCount = (m_EditCount + 1)
End Sub

Private Sub RemoveEdit(ByVal Index As Long)
  Dim j As Long
  For j = Index To (m_EditCount - 2)
    m_Edits(j) = m_Edits(j + 1)
  Next j
  m_EditCount = (m_EditCount - 1)
  Erase m_Edits(m_EditCount).Old
  Erase m_Edits(m_EditCount).Cur
End Sub

'A new step drops those that could be redone; the oldest go while the steps keep too much (never the new one).
Private Sub AddStep(ByVal Pos As Currency, Before() As Byte, After() As Byte)
  Dim j As Long
  For j = m_StepPos To (m_StepCount - 1)
    m_StepBytes = (m_StepBytes - (2@ * (UBound(m_Steps(j).After) + 1)))
    Erase m_Steps(j).Before
    Erase m_Steps(j).After
  Next j
  m_StepCount = m_StepPos
  If m_StepCount = 0 Then
    ReDim m_Steps(0 To 63)
  ElseIf m_StepCount > UBound(m_Steps) Then
    ReDim Preserve m_Steps(0 To (((UBound(m_Steps) + 1) * 2) - 1))
  End If
  m_Steps(m_StepCount).Pos = Pos
  m_Steps(m_StepCount).Before = Before
  m_Steps(m_StepCount).After = After
  m_StepBytes = (m_StepBytes + (2@ * (UBound(After) + 1)))
  m_StepCount = (m_StepCount + 1)
  m_StepPos = m_StepCount
  Do While (m_StepBytes > UNDO_MAX_BYTES) And (m_StepCount > 1)
    m_StepBytes = (m_StepBytes - (2@ * (UBound(m_Steps(0).After) + 1)))
    For j = 0 To (m_StepCount - 2)
      m_Steps(j) = m_Steps(j + 1)
    Next j
    m_StepCount = (m_StepCount - 1)
    Erase m_Steps(m_StepCount).Before
    Erase m_Steps(m_StepCount).After
    m_StepPos = m_StepCount
  Loop
End Sub

'--- Writing (WORKPLAN T3.2) ---

'Writes every changed sector through hWrite: a handle with read and write access to this same source, that
'the caller opened after its own checks (and after locking the volumes the sectors lie in). First each
'changed sector is read through it. Every byte that was changed must still hold what it held when it was
'changed; if one does not, nothing is written. The other bytes of the sector are taken as they are now
'(owner, 2026-12-21: "Always merge"; a dismount, for one, changes the FAT32 boot sector's byte 0x41).
'After the writes each sector is read back: those that read back as written stop
'being changes; one that does not stays a change, with what was read back as its old bytes. The steps of
'Undo start afresh. Returns the sectors written; ErrText says what went wrong, Mismatch counts the sectors
'that read back different.
Public Function WriteChanges(ByVal hWrite As Long, ErrText As String, Mismatch As Long) As Long
  Dim i As Long, j As Long, e As Long, tmp() As Byte, written As Long, now() As Variant
  Mismatch = 0
  ErrText = ""
  If m_EditCount = 0 Then Exit Function
  ReDim tmp(0 To (m_SectorSize - 1))
  ReDim now(0 To (m_EditCount - 1))
  For i = 0 To (m_EditCount - 1)
    e = ReadRaw(hWrite, m_Edits(i).Sector, 1, tmp, 0)
    If e <> 0 Then
      ErrText = ("Nothing was written: sector " & NumText(m_Edits(i).Sector) & " cannot be read before the write: " & ErrorText(e))
      Exit Function
    End If
    If RtlCompareMemory(VarPtr(tmp(0)), VarPtr(m_Edits(i).Old(0)), m_SectorSize) <> m_SectorSize Then
      For j = 0 To (m_SectorSize - 1)
        If (m_Edits(i).Old(j) <> m_Edits(i).Cur(j)) And (tmp(j) <> m_Edits(i).Old(j)) Then
          ErrText = ("Nothing was written: byte +0x" & Hex$(j) & " of sector " & NumText(m_Edits(i).Sector) & " was changed here and has been changed by something else since (" & Right$(("0" & Hex$(m_Edits(i).Old(j))), 2) & " -> " & Right$(("0" & Hex$(tmp(j))), 2) & ").")
          Exit Function
        End If
      Next j
    End If
    now(i) = tmp
  Next i
  'No changed byte was touched: lay the changes over the sectors as they are now.
  For i = 0 To (m_EditCount - 1)
    tmp = now(i)
    For j = 0 To (m_SectorSize - 1)
      If m_Edits(i).Old(j) = m_Edits(i).Cur(j) Then m_Edits(i).Cur(j) = tmp(j)
    Next j
    m_Edits(i).Old = tmp
  Next i
  Erase now
  For i = 0 To (m_EditCount - 1)
    e = WriteRaw(hWrite, m_Edits(i).Sector, m_Edits(i).Cur)
    If e <> 0 Then
      ErrText = ("Writing sector " & NumText(m_Edits(i).Sector) & " failed: " & ErrorText(e))
      Exit For
    End If
    written = (written + 1)
  Next i
  Call FlushFileBuffers(hWrite)
  For i = (written - 1) To 0 Step -1
    e = ReadRaw(hWrite, m_Edits(i).Sector, 1, tmp, 0)
    m_ChangedBytes = (m_ChangedBytes - DiffCount(i))
    If e <> 0 Then
      Mismatch = (Mismatch + 1)
      m_ChangedBytes = (m_ChangedBytes + DiffCount(i))
    ElseIf RtlCompareMemory(VarPtr(tmp(0)), VarPtr(m_Edits(i).Cur(0)), m_SectorSize) = m_SectorSize Then
      RemoveEdit i
    Else
      Mismatch = (Mismatch + 1)
      m_Edits(i).Old = tmp
      m_ChangedBytes = (m_ChangedBytes + DiffCount(i))
    End If
  Next i
  ForgetSteps
  WriteChanges = written
End Function

'Writes one sector (a file's last, partial sector only as far as the file goes). Returns 0 or the Windows error.
Private Function WriteRaw(ByVal h As Long, ByVal Sector As Currency, Bytes() As Byte) As Long
  Dim want As Long, done As Long, pos As Currency
  want = m_SectorSize
  pos = (Sector * m_SectorSize)
  If m_Kind = skFile Then
    If (pos + want) > m_Size Then want = CLng(m_Size - pos)
  End If
  CopyMemory ByVal m_Buffer, VarPtr(Bytes(0)), want
  If SetFilePointerEx(h, (pos / 10000@), 0&, FILE_BEGIN) = 0 Then
    WriteRaw = Err.LastDllError
  ElseIf WriteFile(h, m_Buffer, want, done, 0&) = 0 Then
    WriteRaw = Err.LastDllError
  ElseIf done < want Then
    WriteRaw = 29   'ERROR_WRITE_FAULT
  End If
End Function
