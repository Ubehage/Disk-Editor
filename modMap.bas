Attribute VB_Name = "modMap"
Option Explicit

'The cluster map of a file (WORKPLAN T1.7): its parts (extents) from FSCTL_GET_RETRIEVAL_POINTERS, which needs
'no administrator rights, turned into bytes of its volume and of the disk, for the Structure panel.
'Measured in the VM before this was built (T1.7 Notes, run de-t17m-2):
'  - FAT12, FAT16, FAT32 and exFAT: LCN 0 is the first byte of the data area, which is cluster 2. So
'    cluster = LCN + 2, and the data area start comes from the volume's boot sector (modFat, modExFat).
'  - NTFS: LCN 0 is the volume's first byte.
'  - Error 38 (ERROR_HANDLE_EOF) with no parts: an empty file, or a file whose data NTFS keeps inside its MFT
'    record. LCN -1: a part that is not on the disk (a sparse hole, the freed rest of a compressed unit).
'UI-free: also in tools/readtest. The caller lists the volumes first (modDisk.ListDisksAndVolumes).

Public Type MAP_PART
  Vcn As Currency          'its first cluster in the file
  Count As Currency        'its clusters
  Lcn As Currency          'its first cluster on the volume (Windows' count), -1 = not on the disk
End Type

Public MapPath As String
Public MapVolume As Long           'index in Volumes(), -1 = not a volume modDisk lists
Public MapFileSystem As String
Public MapClusterSize As Long      'bytes, 0 = not known
Public MapSize As Currency         'the file's size in bytes
Public MapAttributes As Long
Public MapOpenError As Long        'opening the file failed with this error (0 = opened)
Public MapError As Long            'asking for the map failed with this error (0 = none; 38 is MapNoClusters)
Public MapNoClusters As Boolean    'Windows says the file has no clusters (error 38)
Public MapParts() As MAP_PART
Public MapPartCount As Long
Public MapTruncated As Boolean     'more parts than MAX_PARTS: the rest are not listed
Public MapClusters As Currency     'clusters on the disk (parts with an LCN)
Public MapDataStart As Currency    'the volume byte of LCN 0 (MapResolve), -1 = not known
Public MapVolumeStart As Currency  'where the volume starts in the open source (MapResolve), -1 = not in it

Private Const FILE_READ_ATTRIBUTES As Long = &H80
Private Const FILE_SHARE_ALL As Long = 7         'read, write, delete
Private Const OPEN_EXISTING As Long = 3
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const FSCTL_GET_RETRIEVAL_POINTERS As Long = &H90073
Private Const ERROR_HANDLE_EOF As Long = 38
Private Const ERROR_MORE_DATA As Long = 234
Private Const FILE_ATTRIBUTE_SPARSE As Long = &H200
Private Const FILE_ATTRIBUTE_COMPRESSED As Long = &H800
Private Const MAP_BUFFER As Long = 65536         'room for 4 095 parts a call
Private Const MAX_PARTS As Long = 200000
Private Const MAX_SHOWN As Long = 2000           'parts the panel lists
Private Const MAX_FIELD_LENGTH As Currency = 2147483647@

Private Declare Function MP_CreateFileW Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function MP_CloseHandle Lib "kernel32" Alias "CloseHandle" (ByVal hObject As Long) As Long
Private Declare Function MP_DeviceIoControl Lib "kernel32" Alias "DeviceIoControl" (ByVal hDevice As Long, ByVal dwIoControlCode As Long, lpInBuffer As Any, ByVal nInBufferSize As Long, lpOutBuffer As Any, ByVal nOutBufferSize As Long, lpBytesReturned As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function MP_GetFileAttributesExW Lib "kernel32" Alias "GetFileAttributesExW" (ByVal lpFileName As Long, ByVal fInfoLevelId As Long, lpFileInformation As Any) As Long
Private Declare Function MP_GetDiskFreeSpaceW Lib "kernel32" Alias "GetDiskFreeSpaceW" (ByVal lpRootPathName As Long, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTotalNumberOfClusters As Long) As Long

'Reads the map of a file. False when the file could not be opened or Windows gave no map (MapOpenError,
'MapError); MapNoClusters is not a failure.
Public Function MapLoad(ByVal Path As String) As Boolean
  Dim h As Long, b() As Byte, inVcn As Currency, got As Long, e As Long, n As Long, i As Long
  Dim start As Currency, nxt As Currency, vol As String, secPerClus As Long, bps As Long, fc As Long, tc As Long
  Dim fa(0 To 35) As Byte, lo As Currency
  MapPath = Path
  MapVolume = -1
  MapFileSystem = ""
  MapClusterSize = 0
  MapSize = 0
  MapAttributes = 0
  MapOpenError = 0
  MapError = 0
  MapNoClusters = False
  MapPartCount = 0
  MapTruncated = False
  MapClusters = 0
  MapDataStart = -1
  MapVolumeStart = -1
  ReDim MapParts(0 To 15)
  'The volume, its file system and cluster size.
  vol = VolumeOfPath(Path)
  If Len(vol) > 0 Then
    For i = 0 To (VolumeCount - 1)
      If StrComp(Volumes(i).GuidPath, vol, vbTextCompare) = 0 Then
        MapVolume = i
        MapFileSystem = Volumes(i).FileSystem
        Exit For
      End If
    Next i
    If MP_GetDiskFreeSpaceW(StrPtr(vol), secPerClus, bps, fc, tc) <> 0 Then MapClusterSize = (secPerClus * bps)
  End If
  'Size and attributes (WIN32_FILE_ATTRIBUTE_DATA: attributes, three times, size high, size low).
  If MP_GetFileAttributesExW(StrPtr(Path), 0&, fa(0)) <> 0 Then
    MapAttributes = GetLong(fa, 0)
    lo = GetLong(fa, 32)
    If lo < 0 Then lo = (lo + 4294967296@)
    MapSize = ((CCur(GetLong(fa, 28)) * 4294967296@) + lo)
  End If
  'The parts: the file is opened only to read its attributes (no administrator rights needed, T1.7 Notes).
  h = MP_CreateFileW(StrPtr(Path), FILE_READ_ATTRIBUTES, FILE_SHARE_ALL, 0&, OPEN_EXISTING, 0&, 0&)
  If h = INVALID_HANDLE_VALUE Then
    MapOpenError = Err.LastDllError
    Exit Function
  End If
  ReDim b(0 To (MAP_BUFFER - 1))
  start = 0
  Do
    'STARTING_VCN_INPUT_BUFFER: a 64-bit number; a Currency holds it as value / 10 000.
    inVcn = (start / 10000@)
    If MP_DeviceIoControl(h, FSCTL_GET_RETRIEVAL_POINTERS, inVcn, 8&, b(0), MAP_BUFFER, got, 0&) <> 0 Then e = 0 Else e = Err.LastDllError
    If (e <> 0) And (e <> ERROR_MORE_DATA) Then Exit Do
    'RETRIEVAL_POINTERS_BUFFER: count, 4 bytes padding, starting VCN, then {next VCN, LCN} per part.
    n = GetLong(b, 0)
    start = GetLarge(b, 8)
    For i = 0 To (n - 1)
      nxt = GetLarge(b, (16 + (16 * i)))
      AddPart start, (nxt - start), GetLarge(b, (24 + (16 * i)))
      start = nxt
    Next i
    If (e = 0) Or (n = 0) Or MapTruncated Then Exit Do
  Loop
  Call MP_CloseHandle(h)
  If e = ERROR_HANDLE_EOF Then
    MapNoClusters = True
  ElseIf (e <> 0) And (e <> ERROR_MORE_DATA) Then
    MapError = e
    Exit Function
  End If
  MapLoad = True
End Function

Private Sub AddPart(ByVal Vcn As Currency, ByVal Count As Currency, ByVal Lcn As Currency)
  If MapPartCount >= MAX_PARTS Then
    MapTruncated = True
    Exit Sub
  End If
  If MapPartCount > UBound(MapParts) Then ReDim Preserve MapParts(0 To ((MapPartCount * 2) + 15))
  With MapParts(MapPartCount)
    .Vcn = Vcn
    .Count = Count
    .Lcn = Lcn
  End With
  If Lcn >= 0 Then MapClusters = (MapClusters + Count)
  MapPartCount = (MapPartCount + 1)
End Sub

'FAT12/16/32 and exFAT: their clusters are numbered from 2 (cluster = LCN + 2).
Public Function MapIsFat() As Boolean
  Select Case UCase$(MapFileSystem)
    Case "FAT", "FAT12", "FAT16", "FAT32", "EXFAT"
      MapIsFat = True
  End Select
End Function

'Where the map's volume starts in the open source (modStruct.LoadLayout has run on it), -1 = it is not in
'the source. Sets MapDataStart: NTFS 0; FAT and exFAT the data area of the volume the decoders found there,
'if its cluster size is the one Windows reports; else -1 (not known).
Public Sub MapResolve(ByVal VolumeStart As Currency)
  Dim v As Long, cs As Long
  MapVolumeStart = VolumeStart
  MapDataStart = -1
  If VolumeStart < 0 Then Exit Sub
  If MapIsFat() Then
    v = FsVolumeAt(VolumeStart)
    If v < 0 Then Exit Sub
    If v < FatVolCount Then
      If FatVols(v).Start <> VolumeStart Then Exit Sub
      cs = (FatVols(v).Bps * FatVols(v).SecPerClus)
    Else
      If ExVols(v - FatVolCount).Start <> VolumeStart Then Exit Sub
      cs = (ExVols(v - FatVolCount).Bps * ExVols(v - FatVolCount).SecPerClus)
    End If
    If cs <> MapClusterSize Then Exit Sub
    MapDataStart = (FsClusterPos(v, 2) - VolumeStart)
  ElseIf UCase$(MapFileSystem) = "NTFS" Then
    MapDataStart = 0
  End If
End Sub

'A part's first byte on its volume, -1 = not known or not on the disk.
Public Function MapPartVolumeByte(ByVal Index As Long) As Currency
  MapPartVolumeByte = -1
  If (MapDataStart < 0) Or (MapClusterSize <= 0) Then Exit Function
  If MapParts(Index).Lcn < 0 Then Exit Function
  MapPartVolumeByte = (MapDataStart + (MapParts(Index).Lcn * MapClusterSize))
End Function

'A part's first byte in the open source, -1 = not in it.
Public Function MapPartPos(ByVal Index As Long) As Currency
  Dim vb As Currency
  MapPartPos = -1
  If MapVolumeStart < 0 Then Exit Function
  vb = MapPartVolumeByte(Index)
  If vb >= 0 Then MapPartPos = (MapVolumeStart + vb)
End Function

'The map for the Structure panel. VolumeName: "E:" or the like; SectorSize: the disk's; DiskOffset: the
'volume's first byte on its disk (-1 = not known); DiskNumber; ErrText: MapOpenError's or MapError's text;
'NoSourceNote: why the sectors are missing when the volume is not in the open source ("" = it is).
'Every part has a row "Part N: file clusters a-b" that is the part's field (its bytes in the source, a click
'goes there), then its cluster on the volume, its volume sector and its disk sector.
Public Sub MapDescribe(Info As STRUCT_INFO, ByVal VolumeName As String, ByVal SectorSize As Long, ByVal DiskOffset As Currency, ByVal DiskNumber As Long, ByVal ErrText As String, ByVal NoSourceNote As String)
  Dim i As Long, k As Long, w As String, vb As Currency, p As Currency, n As Long, last As Currency, s As String
  Info.Title = MapPath
  Info.Where = ""
  Info.Start = 0
  Info.Length = 0
  Info.FieldCount = 0
  ReDim Info.Fields(0 To 15)
  If MapVolume >= 0 Then w = (VolumeName & " (" & MapFileSystem & ")") Else w = "Not on a volume DiskEditor lists"
  If MapOpenError <> 0 Then
    Info.Where = (w & ". The file could not be opened: " & ErrText)
    Exit Sub
  End If
  w = (w & ", " & NumText(MapSize) & " bytes")
  If MapError <> 0 Then
    Info.Where = (w & ". Windows gives no cluster map for it: " & ErrText)
    Exit Sub
  End If
  If MapNoClusters Then
    If MapSize = 0 Then
      Info.Where = (w & ". The file is empty: it has no clusters.")
    ElseIf UCase$(MapFileSystem) = "NTFS" Then
      Info.Where = (w & ". No clusters of its own: NTFS keeps the data of a small file inside its MFT record.")
    Else
      Info.Where = (w & ". Windows reports no clusters for it.")
    End If
    Exit Sub
  End If
  If MapClusterSize > 0 Then w = (w & ", " & NumText(MapClusters) & " clusters of " & NumText(MapClusterSize) & " bytes")
  If MapPartCount = 1 Then w = (w & " in 1 part.") Else w = (w & " in " & NumText(MapPartCount) & " parts.")
  If (MapAttributes And FILE_ATTRIBUTE_COMPRESSED) <> 0 Then w = (w & " Compressed by NTFS: its clusters hold the compressed data.")
  If MapTruncated Then w = (w & " Only the first " & NumText(MAX_PARTS) & " parts are listed.")
  If Len(NoSourceNote) > 0 Then
    w = (w & " " & NoSourceNote)
  ElseIf (MapDataStart < 0) And (MapClusters > 0) Then
    w = (w & " Where its clusters lie on " & MapFileSystem & " is not known here.")
  End If
  Info.Where = w
  n = MapPartCount
  If n > MAX_SHOWN Then n = MAX_SHOWN
  For i = 0 To (n - 1)
    With MapParts(i)
      last = ((.Vcn + .Count) - 1)
      If .Count = 1 Then s = ("Part " & CStr(i + 1) & ": file cluster " & NumText(.Vcn)) Else s = ("Part " & CStr(i + 1) & ": file clusters " & NumText(.Vcn) & "-" & NumText(last))
      p = MapPartPos(i)
      If p >= 0 Then
        AddMapField Info, p, (.Count * MapClusterSize), s, "", p
      Else
        AddMapField Info, -1, 0, s, "", -1
      End If
      If .Lcn < 0 Then
        If (MapAttributes And FILE_ATTRIBUTE_COMPRESSED) <> 0 Then
          AddMapField Info, -1, 0, "  Not on the disk", "compressed away", -1
        ElseIf (MapAttributes And FILE_ATTRIBUTE_SPARSE) <> 0 Then
          AddMapField Info, -1, 0, "  Not on the disk", "sparse, zeros", -1
        Else
          AddMapField Info, -1, 0, "  Not on the disk", "", -1
        End If
      Else
        If MapIsFat() Then
          s = NumText(.Lcn + 2)
          If .Count > 1 Then s = (s & "-" & NumText((.Lcn + 2) + (.Count - 1)))
          AddMapField Info, -1, 0, "  Cluster", s, p
        Else
          s = NumText(.Lcn)
          If .Count > 1 Then s = (s & "-" & NumText(.Lcn + (.Count - 1)))
          AddMapField Info, -1, 0, "  Volume cluster", s, p
        End If
        vb = MapPartVolumeByte(i)
        If (vb >= 0) And (SectorSize > 0) Then
          AddMapField Info, -1, 0, ("  " & VolumeName & " sector"), NumText(Int(vb / SectorSize)), p
          If DiskOffset >= 0 Then AddMapField Info, -1, 0, ("  Disk " & CStr(DiskNumber) & " sector"), NumText(Int((DiskOffset + vb) / SectorSize)), p
        End If
      End If
    End With
  Next i
  If MapPartCount > n Then AddMapField Info, -1, 0, ("... " & NumText(MapPartCount - n) & " more parts"), "", -1
End Sub

'A row of the map: Pos -1 = not in the source (a click does nothing); no offset column (Offset -1).
Private Sub AddMapField(Info As STRUCT_INFO, ByVal Pos As Currency, ByVal Bytes As Currency, ByVal Name As String, ByVal Value As String, ByVal JumpPos As Currency)
  With Info
    If .FieldCount > UBound(.Fields) Then ReDim Preserve .Fields(0 To ((.FieldCount * 2) + 15))
    With .Fields(.FieldCount)
      .Pos = Pos
      If Bytes > MAX_FIELD_LENGTH Then Bytes = MAX_FIELD_LENGTH
      .Length = CLng(Bytes)
      .Offset = -1
      .Name = Name
      .Value = Value
      .Check = CHECK_NONE
      .CheckText = ""
      .JumpPos = JumpPos
    End With
    .FieldCount = (.FieldCount + 1)
  End With
End Sub
