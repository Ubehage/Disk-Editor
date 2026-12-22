Attribute VB_Name = "modDisk"
Option Explicit

'The physical disks and the volumes (WORKPLAN T1.1), and which of them hold the running Windows.
'Every handle here is opened with no access at all (0): only questions that need no read or write access
'are asked (geometry, device property, layout, volume extents). Reading is done by DiskReader.cls.
'Nothing in this module can change a disk.

Global Const PARTSTYLE_MBR As Long = 0
Global Const PARTSTYLE_GPT As Long = 1
Global Const PARTSTYLE_RAW As Long = 2
Global Const PARTSTYLE_UNKNOWN As Long = -1

Global Const FILE_SECTOR_SIZE As Long = 512  'a file is shown in units of 512 bytes

Public Type DISK_INFO
  Number As Long              'N of \\.\PhysicalDriveN
  Path As String              '\\.\PhysicalDriveN
  Model As String             'vendor and product as the device reports them
  Size As Currency            'bytes
  SectorSize As Long          'logical bytes per sector
  PhysicalSectorSize As Long  'physical bytes per sector (0 = not reported)
  Style As Long               'PARTSTYLE_*
  PartitionCount As Long      'partitions in use (MBR: without the empty entries)
  MbrSignature As Long        'the MBR disk signature Windows reports (MBR style only)
  Removable As Boolean
  HoldsWindows As Boolean     'a volume that the running Windows needs lies (partly) on this disk
End Type

Public Type VOLUME_INFO
  GuidPath As String          '\\?\Volume{...}\
  Paths As String             'drive letters and mount points, joined by "  " ("" = none)
  Label As String
  FileSystem As String
  DeviceName As String        '\Device\HarddiskVolumeN
  Size As Currency            'bytes, the sum of its extents (0 = no disk extents, e.g. a CD)
  ExtentCount As Long
  DiskNumber As Long          'the disk of the first extent, -1 = none
  Offset As Currency          'the first extent's start on that disk, in bytes
  ExtentDisks As String       '",0,1," : every disk the volume has an extent on
  HoldsWindows As Boolean
  WindowsRole As String       '"Windows", "boot", "paging file" (joined by ", " when more than one)
End Type

Global Disks() As DISK_INFO
Global DiskCount As Long
Global Volumes() As VOLUME_INFO
Global VolumeCount As Long

Private Const FILE_SHARE_READ As Long = &H1
Private Const FILE_SHARE_WRITE As Long = &H2
Private Const OPEN_EXISTING As Long = 3
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const MAX_DISKS As Long = 64

'Control codes. All of them have FILE_ANY_ACCESS: they work on a handle opened with no access.
Private Const IOCTL_DISK_GET_DRIVE_GEOMETRY_EX As Long = &H700A0
Private Const IOCTL_DISK_GET_DRIVE_LAYOUT_EX As Long = &H70050
Private Const IOCTL_STORAGE_QUERY_PROPERTY As Long = &H2D1400
Private Const IOCTL_VOLUME_GET_VOLUME_DISK_EXTENTS As Long = &H560000

Private Const STORAGE_DEVICE_PROPERTY As Long = 0
Private Const STORAGE_ACCESS_ALIGNMENT_PROPERTY As Long = 6

Private Const HKEY_LOCAL_MACHINE As Long = &H80000002
Private Const KEY_READ As Long = &H20019
Private Const KEY_WOW64_64KEY As Long = &H100

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function DeviceIoControl Lib "kernel32" (ByVal hDevice As Long, ByVal dwIoControlCode As Long, lpInBuffer As Any, ByVal nInBufferSize As Long, lpOutBuffer As Any, ByVal nOutBufferSize As Long, lpBytesReturned As Long, ByVal lpOverlapped As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Function FindFirstVolumeW Lib "kernel32" (ByVal lpszVolumeName As Long, ByVal cchBufferLength As Long) As Long
Private Declare Function FindNextVolumeW Lib "kernel32" (ByVal hFindVolume As Long, ByVal lpszVolumeName As Long, ByVal cchBufferLength As Long) As Long
Private Declare Function FindVolumeClose Lib "kernel32" (ByVal hFindVolume As Long) As Long
Private Declare Function GetVolumePathNamesForVolumeNameW Lib "kernel32" (ByVal lpszVolumeName As Long, ByVal lpszVolumePathNames As Long, ByVal cchBufferLength As Long, lpcchReturnLength As Long) As Long
Private Declare Function GetVolumeInformationW Lib "kernel32" (ByVal lpRootPathName As Long, ByVal lpVolumeNameBuffer As Long, ByVal nVolumeNameSize As Long, lpVolumeSerialNumber As Long, lpMaximumComponentLength As Long, lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As Long, ByVal nFileSystemNameSize As Long) As Long
Private Declare Function QueryDosDeviceW Lib "kernel32" (ByVal lpDeviceName As Long, ByVal lpTargetPath As Long, ByVal ucchMax As Long) As Long
Private Declare Function GetWindowsDirectoryW Lib "kernel32" (ByVal lpBuffer As Long, ByVal uSize As Long) As Long
Private Declare Function GetVolumePathNameW Lib "kernel32" (ByVal lpszFileName As Long, ByVal lpszVolumePathName As Long, ByVal cchBufferLength As Long) As Long
Private Declare Function GetVolumeNameForVolumeMountPointW Lib "kernel32" (ByVal lpszVolumeMountPoint As Long, ByVal lpszVolumeName As Long, ByVal cchBufferLength As Long) As Long
Private Declare Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As Long, ByVal lpSubKey As Long, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValueExW Lib "advapi32" (ByVal hKey As Long, ByVal lpValueName As Long, ByVal lpReserved As Long, lpType As Long, lpData As Any, lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long

'Fills Disks() and Volumes() anew, and marks what holds the running Windows.
Public Sub ListDisksAndVolumes()
  ListDisks
  ListVolumes
  MarkWindows
End Sub

'The index in Disks() of disk number Number, -1 if there is none.
Public Function DiskIndex(ByVal Number As Long) As Long
  Dim i As Long
  DiskIndex = -1
  For i = 0 To (DiskCount - 1)
    If Disks(i).Number = Number Then
      DiskIndex = i
      Exit Function
    End If
  Next i
End Function

Private Sub ListDisks()
  Dim n As Long, h As Long, d As DISK_INFO, blank As DISK_INFO
  DiskCount = 0
  ReDim Disks(0)
  For n = 0 To (MAX_DISKS - 1)
    h = OpenNoAccess("\\.\PhysicalDrive" & CStr(n))
    If h <> INVALID_HANDLE_VALUE Then
      d = blank
      d.Number = n
      d.Path = ("\\.\PhysicalDrive" & CStr(n))
      ReadGeometry h, d
      ReadDeviceProperty h, d
      ReadLayout h, d
      Call CloseHandle(h)
      ReDim Preserve Disks(DiskCount)
      Disks(DiskCount) = d
      DiskCount = (DiskCount + 1)
    End If
  Next n
End Sub

Private Function OpenNoAccess(ByVal Path As String) As Long
  OpenNoAccess = CreateFileW(StrPtr(Path), 0&, (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0&, OPEN_EXISTING, 0&, 0&)
End Function

'DISK_GEOMETRY_EX: Cylinders (8), MediaType (4), TracksPerCylinder (4), SectorsPerTrack (4),
'BytesPerSector (4, at 20), DiskSize (8, at 24).
Private Sub ReadGeometry(ByVal h As Long, d As DISK_INFO)
  Dim b(0 To 255) As Byte, ret As Long
  If DeviceIoControl(h, IOCTL_DISK_GET_DRIVE_GEOMETRY_EX, ByVal 0&, 0&, b(0), 256&, ret, 0&) = 0 Then Exit Sub
  If ret < 32 Then Exit Sub
  d.SectorSize = GetLong(b, 20)
  d.Size = GetLarge(b, 24)
End Sub

'STORAGE_DEVICE_DESCRIPTOR: RemovableMedia (1, at 10), VendorIdOffset (at 12), ProductIdOffset (at 16).
'STORAGE_ACCESS_ALIGNMENT_DESCRIPTOR: BytesPerLogicalSector (at 16), BytesPerPhysicalSector (at 20).
Private Sub ReadDeviceProperty(ByVal h As Long, d As DISK_INFO)
  Dim q(0 To 11) As Byte, b(0 To 1023) As Byte, ret As Long, v As String, p As String
  q(0) = STORAGE_DEVICE_PROPERTY
  If DeviceIoControl(h, IOCTL_STORAGE_QUERY_PROPERTY, q(0), 12&, b(0), 1024&, ret, 0&) <> 0 Then
    If ret >= 20 Then
      d.Removable = (b(10) <> 0)
      v = AnsiAt(b, GetLong(b, 12), ret)
      p = AnsiAt(b, GetLong(b, 16), ret)
      d.Model = Trim$(Trim$(v) & " " & Trim$(p))
    End If
  End If
  Erase b
  q(0) = STORAGE_ACCESS_ALIGNMENT_PROPERTY
  If DeviceIoControl(h, IOCTL_STORAGE_QUERY_PROPERTY, q(0), 12&, b(0), 1024&, ret, 0&) <> 0 Then
    If ret >= 24 Then d.PhysicalSectorSize = GetLong(b, 20)
  End If
End Sub

'DRIVE_LAYOUT_INFORMATION_EX: PartitionStyle (4), PartitionCount (4), the MBR/GPT part (40), then
'PARTITION_INFORMATION_EX entries of 144 bytes. In an MBR entry, PartitionType is the byte at 32: 0 = empty.
'On a disk that was never initialized (no MBR), Windows still answers "MBR", with signature 0 and no
'partitions (measured in the VM, T1.1); such a disk is shown as RAW, as Windows' Disk Management does.
Private Sub ReadLayout(ByVal h As Long, d As DISK_INFO)
  Const ENTRY As Long = 144
  Const FIRST As Long = 48
  Dim b() As Byte, ret As Long, n As Long, i As Long
  ReDim b(0 To (FIRST + (ENTRY * 256) - 1))
  d.Style = PARTSTYLE_UNKNOWN
  If DeviceIoControl(h, IOCTL_DISK_GET_DRIVE_LAYOUT_EX, ByVal 0&, 0&, b(0), (UBound(b) + 1), ret, 0&) = 0 Then Exit Sub
  If ret < 8 Then Exit Sub
  d.Style = GetLong(b, 0)
  n = GetLong(b, 4)
  If d.Style = PARTSTYLE_MBR Then
    For i = 0 To (n - 1)
      If (FIRST + (ENTRY * i) + 32) < ret Then
        If b(FIRST + (ENTRY * i) + 32) <> 0 Then d.PartitionCount = (d.PartitionCount + 1)
      End If
    Next i
    d.MbrSignature = GetLong(b, 8)
    If (d.MbrSignature = 0) And (d.PartitionCount = 0) Then d.Style = PARTSTYLE_RAW
  ElseIf d.Style = PARTSTYLE_GPT Then
    d.PartitionCount = n
  End If
End Sub

Private Sub ListVolumes()
  Dim h As Long, buf As String, v As VOLUME_INFO, blank As VOLUME_INFO
  VolumeCount = 0
  ReDim Volumes(0)
  buf = String$(300, vbNullChar)
  h = FindFirstVolumeW(StrPtr(buf), 300&)
  If h = INVALID_HANDLE_VALUE Then Exit Sub
  Do
    v = blank
    v.GuidPath = CutAtNull(buf)
    ReadVolume v
    ReDim Preserve Volumes(VolumeCount)
    Volumes(VolumeCount) = v
    VolumeCount = (VolumeCount + 1)
    buf = String$(300, vbNullChar)
  Loop While FindNextVolumeW(h, StrPtr(buf), 300&) <> 0
  Call FindVolumeClose(h)
End Sub

Private Sub ReadVolume(v As VOLUME_INFO)
  Dim buf As String, ret As Long, names() As String, i As Long, label As String, fs As String, serial As Long, maxLen As Long, flags As Long
  Dim inner As String, h As Long
  'Drive letters and mount points: a list of strings, each ended by a null, the list by a second null.
  buf = String$(1024, vbNullChar)
  If GetVolumePathNamesForVolumeNameW(StrPtr(v.GuidPath), StrPtr(buf), 1024&, ret) <> 0 Then
    names = Split(buf, vbNullChar)
    For i = 0 To UBound(names)
      If Len(names(i)) = 0 Then Exit For
      If Len(v.Paths) > 0 Then v.Paths = (v.Paths & "  ")
      v.Paths = (v.Paths & names(i))
    Next i
  End If
  label = String$(261, vbNullChar)
  fs = String$(261, vbNullChar)
  If GetVolumeInformationW(StrPtr(v.GuidPath), StrPtr(label), 261&, serial, maxLen, flags, StrPtr(fs), 261&) <> 0 Then
    v.Label = CutAtNull(label)
    v.FileSystem = CutAtNull(fs)
  End If
  '"\\?\Volume{...}\" -> "Volume{...}" for QueryDosDevice, "\\?\Volume{...}" to open the volume itself.
  inner = v.GuidPath
  If Right$(inner, 1) = "\" Then inner = Left$(inner, (Len(inner) - 1))
  buf = String$(300, vbNullChar)
  If QueryDosDeviceW(StrPtr(Mid$(inner, 5)), StrPtr(buf), 300&) <> 0 Then v.DeviceName = CutAtNull(buf)
  v.DiskNumber = -1
  h = OpenNoAccess(inner)
  If h <> INVALID_HANDLE_VALUE Then
    ReadExtents h, v
    Call CloseHandle(h)
  End If
End Sub

'VOLUME_DISK_EXTENTS: NumberOfDiskExtents (4), padding (4), then DISK_EXTENT entries of 24 bytes:
'DiskNumber (4), padding (4), StartingOffset (8), ExtentLength (8).
Private Sub ReadExtents(ByVal h As Long, v As VOLUME_INFO)
  Dim b(0 To 4095) As Byte, ret As Long, n As Long, i As Long, p As Long
  If DeviceIoControl(h, IOCTL_VOLUME_GET_VOLUME_DISK_EXTENTS, ByVal 0&, 0&, b(0), 4096&, ret, 0&) = 0 Then Exit Sub
  n = GetLong(b, 0)
  v.ExtentDisks = ","
  For i = 0 To (n - 1)
    p = (8 + (24 * i))
    If (p + 24) > ret Then Exit For
    If i = 0 Then
      v.DiskNumber = GetLong(b, p)
      v.Offset = GetLarge(b, (p + 8))
    End If
    v.Size = (v.Size + GetLarge(b, (p + 16)))
    v.ExtentDisks = (v.ExtentDisks & CStr(GetLong(b, p)) & ",")
    v.ExtentCount = (v.ExtentCount + 1)
  Next i
End Sub

'Marks the volumes the running Windows needs, and every disk they lie on: the Windows volume, the system
'(boot) partition Windows started from, and each volume with a paging file.
Private Sub MarkWindows()
  Dim buf As String, winVol As String, sysDev As String, pages() As String, i As Long, k As Long, p As String
  buf = String$(300, vbNullChar)
  If GetWindowsDirectoryW(StrPtr(buf), 300&) <> 0 Then
    winVol = VolumeOfPath(CutAtNull(buf))
    MarkVolume winVol, "", "Windows"
  End If
  sysDev = RegString("SYSTEM\Setup", "SystemPartition")
  If Len(sysDev) > 0 Then MarkVolume "", sysDev, "boot"
  'Paging files in use, as "\??\C:\pagefile.sys".
  pages = Split(RegString("SYSTEM\CurrentControlSet\Control\Session Manager\Memory Management", "ExistingPageFiles"), vbNullChar)
  For i = 0 To UBound(pages)
    p = pages(i)
    If Left$(p, 4) = "\??\" Then p = Mid$(p, 5)
    If Len(p) >= 3 Then MarkVolume VolumeOfPath(p), "", "paging file"
  Next i
  For i = 0 To (VolumeCount - 1)
    If Volumes(i).HoldsWindows Then
      For k = 0 To (DiskCount - 1)
        If InStr(Volumes(i).ExtentDisks, ("," & CStr(Disks(k).Number) & ",")) > 0 Then Disks(k).HoldsWindows = True
      Next k
    End If
  Next i
End Sub

'Marks the volume with GuidPath (or, if that is "", with DeviceName).
Private Sub MarkVolume(ByVal GuidPath As String, ByVal DeviceName As String, ByVal Role As String)
  Dim i As Long, hit As Boolean
  For i = 0 To (VolumeCount - 1)
    If Len(GuidPath) > 0 Then
      hit = (StrComp(Volumes(i).GuidPath, GuidPath, vbTextCompare) = 0)
    Else
      hit = (StrComp(Volumes(i).DeviceName, DeviceName, vbTextCompare) = 0)
    End If
    If hit Then
      Volumes(i).HoldsWindows = True
      If InStr(Volumes(i).WindowsRole, Role) = 0 Then
        If Len(Volumes(i).WindowsRole) > 0 Then Volumes(i).WindowsRole = (Volumes(i).WindowsRole & ", ")
        Volumes(i).WindowsRole = (Volumes(i).WindowsRole & Role)
      End If
    End If
  Next i
End Sub

'"\\?\Volume{...}\" of the volume a path lies on, "" if not found.
Public Function VolumeOfPath(ByVal Path As String) As String
  Dim mp As String, vol As String
  mp = String$(300, vbNullChar)
  If GetVolumePathNameW(StrPtr(Path), StrPtr(mp), 300&) = 0 Then Exit Function
  vol = String$(300, vbNullChar)
  If GetVolumeNameForVolumeMountPointW(StrPtr(CutAtNull(mp)), StrPtr(vol), 300&) = 0 Then Exit Function
  VolumeOfPath = CutAtNull(vol)
End Function

'A REG_SZ or REG_MULTI_SZ value under HKEY_LOCAL_MACHINE (a multi-string keeps its nulls), "" if missing.
Private Function RegString(ByVal SubKey As String, ByVal ValueName As String) As String
  Dim hKey As Long, typ As Long, cb As Long, b() As Byte, s As String
  If RegOpenKeyExW(HKEY_LOCAL_MACHINE, StrPtr(SubKey), 0&, (KEY_READ Or KEY_WOW64_64KEY), hKey) <> 0 Then Exit Function
  If RegQueryValueExW(hKey, StrPtr(ValueName), 0&, typ, ByVal 0&, cb) = 0 Then
    If cb > 1 Then
      ReDim b(0 To (cb - 1))
      If RegQueryValueExW(hKey, StrPtr(ValueName), 0&, typ, b(0), cb) = 0 Then
        s = b
        Do While Right$(s, 1) = vbNullChar
          s = Left$(s, (Len(s) - 1))
        Loop
        RegString = s
      End If
    End If
  End If
  Call RegCloseKey(hKey)
End Function

Public Function CutAtNull(ByVal s As String) As String
  Dim p As Long
  p = InStr(s, vbNullChar)
  If p > 0 Then CutAtNull = Left$(s, (p - 1)) Else CutAtNull = s
End Function

Public Function GetLong(b() As Byte, ByVal Offset As Long) As Long
  Dim v As Long
  CopyMemory v, b(Offset), 4&
  GetLong = v
End Function

'A 64-bit little-endian number as a Currency of whole units (bytes, sectors).
Public Function GetLarge(b() As Byte, ByVal Offset As Long) As Currency
  Dim c As Currency
  CopyMemory c, b(Offset), 8&
  GetLarge = (c * 10000@)
End Function

'A null-ended ANSI string at Offset of b, "" if Offset is 0 or outside the first Size bytes.
Private Function AnsiAt(b() As Byte, ByVal Offset As Long, ByVal Size As Long) As String
  Dim n As Long, s As String
  If (Offset <= 0) Or (Offset >= Size) Then Exit Function
  n = lstrlenA(VarPtr(b(Offset)))
  If (Offset + n) > Size Then n = (Size - Offset)
  If n <= 0 Then Exit Function
  s = String$(n, vbNullChar)
  CopyMemory ByVal s, b(Offset), n
  AnsiAt = s
End Function
