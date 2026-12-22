Attribute VB_Name = "modFat"
Option Explicit

'FAT12, FAT16 and FAT32 (WORKPLAN T1.5): finds the FAT volumes of a source (modStruct.LoadLayout asks for
'each partition start, and for sector 0 of a volume or an image) and describes, for the Structure panel
'and tools/readtest, the boot sector, the FSInfo sector, the backup boot sector, the FAT (one sector of
'cluster entries at a time), directory entries (long names joined to their short entry) and data clusters.
'Follows cluster chains. The FAT type comes from the number of clusters, as Microsoft's FAT specification
'says, not from the "FAT12/FAT16" text in the boot sector. Only reads.

Public Type FAT_VOLUME
  Start As Currency        'its first byte in the source
  StartSector As Currency  'its first sector in the source
  OnDisk As Boolean        'it lies on a disk (or a disk image): its sectors are also named as disk sectors
  EbrSector As Currency    'in a logical partition: the sector of its EBR (0 = not in one)
  FatType As Long          '12, 16 or 32
  Bps As Long              'bytes per sector, from the boot sector
  SecPerClus As Long       'sectors per cluster
  ClusterBytes As Long
  Reserved As Long
  NumFats As Long
  FatSize As Long          'sectors per FAT
  RootEntries As Long      'FAT12/16: entries in the fixed root directory
  RootDirSectors As Long
  FirstData As Long        'the volume sector of cluster 2
  TotalSectors As Currency
  ClusterCount As Long     'clusters 2 .. ClusterCount + 1
  RootCluster As Long      'FAT32
  FsInfo As Long           'FAT32, volume sector (0 = none)
  BackupBoot As Long       'FAT32, volume sector (0 = none)
  Label As String
  Serial As Long
End Type

'An entry FatWalk found (for the test program).
Public Type FAT_ENTRY
  Path As String           'the folder holding it, "\" = the root
  LongName As String       'the long name, or the short name with its case flags
  ShortName As String
  Attr As Long
  Size As Currency
  FirstCluster As Long
  Modified As String       '"2026-12-17 14:03:22"
  Created As String        '"2026-12-17 14:03:22.45"
  LfnOK As Boolean         'False when long name entries are there but do not belong to it
  Pos As Currency          'its short entry's first byte
End Type

Public FatVols() As FAT_VOLUME
Public FatVolCount As Long
Public FatEntries() As FAT_ENTRY
Public FatEntryCount As Long

'The long name entries read so far in front of a short entry (FatWalk).
Private Type LFN_STATE
  Name As String
  Check As Long
  NextSeq As Long          'the sequence number the next long name entry must have; 0 = complete
  Active As Boolean
End Type

Private Const ATTR_READONLY As Long = &H1
Private Const ATTR_HIDDEN As Long = &H2
Private Const ATTR_SYSTEM As Long = &H4
Private Const ATTR_VOLUME As Long = &H8
Private Const ATTR_DIRECTORY As Long = &H10
Private Const ATTR_ARCHIVE As Long = &H20
Private Const ATTR_LFN As Long = &HF
Private Const CACHE_BYTES As Long = 65536
Private Const MAX_DIRS As Long = 20000        'the directory map gives up past this many folders
Private Const MAX_ENTRIES As Long = 200000

Private Declare Sub FT_CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private FReader As DiskReader
Private FCacheStart As Currency   'a block of FAT bytes, -1 = none
Private FCache() As Byte
Private FCacheLen As Long
Private DirMap As Collection      'key "v:c" -> the path of the folder that cluster c belongs to
Private DirMapDone() As Boolean
Private DirMapFull() As Boolean   'every folder was walked

'--- Finding the volumes ---

Public Sub FatClear(Reader As DiskReader)
  Set FReader = Reader
  FatVolCount = 0
  ReDim FatVols(0 To 0)
  FatEntryCount = 0
  ReDim FatEntries(0 To 0)
  FCacheStart = -1
  Set DirMap = New Collection
  ReDim DirMapDone(0 To 0)
  ReDim DirMapFull(0 To 0)
End Sub

'True when the sector bytes are a FAT boot sector (not NTFS or exFAT).
Public Function IsFatBoot(b() As Byte) As Boolean
  Dim bps As Long, nSpc As Long, oem As String
  If UBound(b) < 511 Then Exit Function
  If Not (((b(0) = &HEB) And (b(2) = &H90)) Or (b(0) = &HE9)) Then Exit Function
  If (b(510) <> &H55) Or (b(511) <> &HAA) Then Exit Function
  oem = Chr$(b(3)) & Chr$(b(4)) & Chr$(b(5)) & Chr$(b(6)) & Chr$(b(7))
  If (oem = "NTFS ") Or (oem = "EXFAT") Then Exit Function
  bps = U16(b, &HB)
  If (bps <> 512) And (bps <> 1024) And (bps <> 2048) And (bps <> 4096) Then Exit Function
  nSpc = b(&HD)
  If (nSpc = 0) Or ((nSpc And (nSpc - 1)) <> 0) Then Exit Function
  If U16(b, &HE) = 0 Then Exit Function
  If b(&H10) = 0 Then Exit Function
  If (U16(b, &H13) = 0) And (U32(b, &H20) = 0) Then Exit Function
  If (U16(b, &H16) = 0) And (U32(b, &H24) = 0) Then Exit Function
  IsFatBoot = True
End Function

'Adds the volume at a sector of the source when its first sector is a FAT boot sector. EbrSector: the
'EBR of the logical partition it is in (0 = none).
Public Function FatTryAdd(ByVal Sector As Currency, ByVal OnDisk As Boolean, Optional ByVal EbrSector As Currency = 0) As Boolean
  Dim b() As Byte, v As FAT_VOLUME, dataSec As Currency, i As Long
  If FReader Is Nothing Then Exit Function
  If ReadBytes((Sector * FReader.SectorSize), 512, b) = False Then Exit Function
  If IsFatBoot(b) = False Then Exit Function
  For i = 0 To (FatVolCount - 1)
    If FatVols(i).StartSector = Sector Then Exit Function
  Next i
  With v
    .StartSector = Sector
    .Start = (Sector * FReader.SectorSize)
    .OnDisk = OnDisk
    .EbrSector = EbrSector
    .Bps = U16(b, &HB)
    .SecPerClus = b(&HD)
    .ClusterBytes = (.Bps * .SecPerClus)
    .Reserved = U16(b, &HE)
    .NumFats = b(&H10)
    .RootEntries = U16(b, &H11)
    .RootDirSectors = (((.RootEntries * 32) + (.Bps - 1)) \ .Bps)
    If U16(b, &H16) > 0 Then .FatSize = U16(b, &H16) Else .FatSize = CLng(U32(b, &H24))
    If U16(b, &H13) > 0 Then .TotalSectors = U16(b, &H13) Else .TotalSectors = U32(b, &H20)
    .FirstData = ((.Reserved + (.NumFats * .FatSize)) + .RootDirSectors)
    dataSec = (.TotalSectors - .FirstData)
    If dataSec <= 0 Then Exit Function
    .ClusterCount = CLng(Int(CDbl(dataSec) / .SecPerClus))
    If .ClusterCount < 4085 Then
      .FatType = 12
    ElseIf .ClusterCount < 65525 Then
      .FatType = 16
    Else
      .FatType = 32
    End If
    If .FatType = 32 Then
      .RootCluster = CLng(U32(b, &H2C))
      .FsInfo = U16(b, &H30)
      .BackupBoot = U16(b, &H32)
      If .BackupBoot = &HFFFF& Then .BackupBoot = 0
      If .FsInfo = &HFFFF& Then .FsInfo = 0
      .Serial = SLong32(b, &H43)
      .Label = Trim$(AsciiText(b, &H47, 11))
    Else
      .Serial = SLong32(b, &H27)
      .Label = Trim$(AsciiText(b, &H2B, 11))
    End If
  End With
  If FatVolCount > UBound(FatVols) Then ReDim Preserve FatVols(0 To ((FatVolCount * 2) + 3))
  FatVols(FatVolCount) = v
  FatVolCount = (FatVolCount + 1)
  ReDim Preserve DirMapDone(0 To FatVolCount)
  ReDim Preserve DirMapFull(0 To FatVolCount)
  FatTryAdd = True
End Function

'The FAT volume holding a byte, -1 = none.
Public Function FatVolumeAt(ByVal Pos As Currency) As Long
  Dim i As Long
  FatVolumeAt = -1
  For i = 0 To (FatVolCount - 1)
    With FatVols(i)
      If (Pos >= .Start) And (Pos < (.Start + (.TotalSectors * .Bps))) Then
        FatVolumeAt = i
        Exit Function
      End If
    End With
  Next i
End Function

'The cluster holding a byte of volume v, -1 outside its data area.
Public Function FatClusterAt(ByVal v As Long, ByVal Pos As Currency) As Long
  Dim rel As Currency
  FatClusterAt = -1
  With FatVols(v)
    rel = (DivFloor((Pos - .Start), .Bps) - .FirstData)
    If rel < 0 Then Exit Function
    rel = DivFloor(rel, .SecPerClus)
    If rel >= .ClusterCount Then Exit Function
    FatClusterAt = (CLng(rel) + 2)
  End With
End Function

'The first byte of a cluster.
Public Function FatClusterPos(ByVal v As Long, ByVal Cluster As Long) As Currency
  With FatVols(v)
    FatClusterPos = (.Start + ((CCur(.FirstData) + (CCur(Cluster - 2) * .SecPerClus)) * .Bps))
  End With
End Function

'The first byte of a cluster's entry in FAT copy Copy (0 = the first FAT).
Public Function FatEntryPos(ByVal v As Long, ByVal Copy As Long, ByVal Cluster As Long) As Currency
  With FatVols(v)
    FatEntryPos = (.Start + ((CCur(.Reserved) + (CCur(Copy) * .FatSize)) * .Bps) + EntryOffset(v, Cluster))
  End With
End Function

Private Function EntryOffset(ByVal v As Long, ByVal Cluster As Long) As Currency
  Select Case FatVols(v).FatType
    Case 12: EntryOffset = (CCur(Cluster) + (Cluster \ 2))
    Case 16: EntryOffset = (CCur(Cluster) * 2)
    Case Else: EntryOffset = (CCur(Cluster) * 4)
  End Select
End Function

'The value of a cluster's FAT entry (FAT32 without its 4 top bits); -1 when it cannot be read.
Public Function FatValue(ByVal v As Long, ByVal Copy As Long, ByVal Cluster As Long) As Long
  Dim b() As Byte, x As Long
  FatValue = -1
  If CachedBytes(FatEntryPos(v, Copy, Cluster), 4, b) = False Then Exit Function
  Select Case FatVols(v).FatType
    Case 12
      x = (b(0) + (b(1) * 256&))
      If (Cluster And 1) <> 0 Then x = (x \ 16) Else x = (x And &HFFF&)
    Case 16
      x = (b(0) + (b(1) * 256&))
    Case Else
      x = ((b(0) + (b(1) * 256&)) + (b(2) * 65536)) + ((b(3) And &HF) * 16777216)
  End Select
  FatValue = x
End Function

'The next cluster of a chain, or -1 at its end (end mark, free, bad, out of range).
Public Function FatNext(ByVal v As Long, ByVal Cluster As Long) As Long
  Dim x As Long
  FatNext = -1
  x = FatValue(v, 0, Cluster)
  If (x >= 2) And (x < (FatVols(v).ClusterCount + 2)) Then FatNext = x
End Function

'What a FAT entry's value means.
Public Function FatValueText(ByVal v As Long, ByVal x As Long) As String
  Dim eoc As Long, bad As Long
  Select Case FatVols(v).FatType
    Case 12
      eoc = &HFF8&
      bad = &HFF7&
    Case 16
      eoc = &HFFF8&
      bad = &HFFF7&
    Case Else
      eoc = &HFFFFFF8
      bad = &HFFFFFF7
  End Select
  If x < 0 Then
    FatValueText = "(could not be read)"
  ElseIf x = 0 Then
    FatValueText = "free"
  ElseIf x = 1 Then
    FatValueText = "reserved (1)"
  ElseIf x >= eoc Then
    FatValueText = "end of chain"
  ElseIf x = bad Then
    FatValueText = "bad cluster"
  ElseIf x >= (FatVols(v).ClusterCount + 2) Then
    FatValueText = ("invalid " & NumText(x))
  Else
    FatValueText = ("next " & NumText(x))
  End If
End Function

'A chain as ranges ("5-7,12,20-21"), at most MaxRanges of them ("..." after). "" for cluster 0.
Public Function FatChainText(ByVal v As Long, ByVal First As Long, ByVal MaxRanges As Long) As String
  Dim c As Long, a As Long, prev As Long, n As Long, s As String, steps As Long, nx As Long
  If (First < 2) Or (First >= (FatVols(v).ClusterCount + 2)) Then Exit Function
  c = First
  a = c
  prev = c
  Do
    steps = (steps + 1)
    nx = FatNext(v, c)
    If (nx = (prev + 1)) And (steps <= FatVols(v).ClusterCount) Then
      prev = nx
      c = nx
    Else
      If a = prev Then s = (s & "," & CStr(a)) Else s = (s & "," & CStr(a) & "-" & CStr(prev))
      n = (n + 1)
      If (nx < 0) Or (steps > FatVols(v).ClusterCount) Then Exit Do
      If n >= MaxRanges Then
        s = (s & ",...")
        Exit Do
      End If
      a = nx
      prev = nx
      c = nx
    End If
  Loop
  FatChainText = Mid$(s, 2)
End Function

'--- Walking the folders ---

'Every file and folder of a volume into FatEntries (at most MAX_ENTRIES), and the folders' clusters into
'the directory map. False when the walk stopped early.
Public Function FatWalk(ByVal v As Long) As Boolean
  Dim qc() As Long, qp() As String, qn As Long, qi As Long, ok As Boolean
  FatEntryCount = 0
  ReDim FatEntries(0 To 63)
  ReDim qc(0 To 63)
  ReDim qp(0 To 63)
  ok = True
  If FatVols(v).FatType = 32 Then qc(0) = FatVols(v).RootCluster Else qc(0) = 0
  qp(0) = "\"
  qn = 1
  Do While qi < qn
    If (qi >= MAX_DIRS) Or (FatEntryCount >= MAX_ENTRIES) Then
      ok = False
      Exit Do
    End If
    WalkDir v, qc(qi), qp(qi), qc, qp, qn
    qi = (qi + 1)
  Loop
  DirMapDone(v) = True
  DirMapFull(v) = ok
  FatWalk = ok
End Function

'One folder: its entries, its clusters into the map, its subfolders onto the queue.
Private Sub WalkDir(ByVal v As Long, ByVal First As Long, ByVal Path As String, qc() As Long, qp() As String, qn As Long)
  Dim b() As Byte, c As Long, steps As Long, st As LFN_STATE, done As Boolean, prev As Long
  If First = 0 Then
    With FatVols(v)
      If .RootDirSectors = 0 Then Exit Sub
      If ReadBytes((.Start + (CCur(.Reserved + (.NumFats * .FatSize)) * .Bps)), (.RootDirSectors * .Bps), b) = False Then Exit Sub
    End With
    Call ParseDir(v, b, (FatVols(v).Start + (CCur(FatVols(v).Reserved + (FatVols(v).NumFats * FatVols(v).FatSize)) * FatVols(v).Bps)), Path, st, qc, qp, qn)
    Exit Sub
  End If
  'Every cluster of the chain is the folder's, also past its end mark; the map keeps the cluster before
  'each one, for long names that begin in the cluster before (DescribeDirEntry).
  c = First
  Do While (c >= 2) And (c < (FatVols(v).ClusterCount + 2))
    On Error Resume Next
    DirMap.Add (Path & vbTab & CStr(prev)), (CStr(v) & ":" & CStr(c))
    On Error GoTo 0
    If done = False Then
      If ReadBytes(FatClusterPos(v, c), FatVols(v).ClusterBytes, b) Then done = ParseDir(v, b, FatClusterPos(v, c), Path, st, qc, qp, qn) Else done = True
    End If
    steps = (steps + 1)
    If steps > FatVols(v).ClusterCount Then Exit Do
    prev = c
    c = FatNext(v, c)
  Loop
End Sub

'The entries of one block of a folder; True at the end mark (a first byte 0).
Private Function ParseDir(ByVal v As Long, b() As Byte, ByVal BasePos As Currency, ByVal Path As String, st As LFN_STATE, qc() As Long, qp() As String, qn As Long) As Boolean
  Dim k As Long, o As Long, f As Long, a As Long, e As FAT_ENTRY, sn As String, fc As Long
  For k = 0 To ((UBound(b) + 1) \ 32) - 1
    o = (k * 32)
    f = b(o)
    a = b(o + 11)
    If f = 0 Then
      ParseDir = True
      Exit Function
    ElseIf f = &HE5 Then
      st.Active = False
    ElseIf (a And &H3F) = ATTR_LFN Then
      If (f And &H40) <> 0 Then
        st.Name = LfnPart(b, o)
        st.Check = b(o + 13)
        st.NextSeq = ((f And &H1F) - 1)
        st.Active = True
      ElseIf st.Active And ((f And &H1F) = st.NextSeq) And (b(o + 13) = st.Check) Then
        st.Name = (LfnPart(b, o) & st.Name)
        st.NextSeq = (st.NextSeq - 1)
      Else
        st.Active = False
      End If
    ElseIf ((a And ATTR_VOLUME) <> 0) And ((a And ATTR_DIRECTORY) = 0) Then
      st.Active = False
    Else
      sn = ShortName(b, o, False)
      If (sn <> ".") And (sn <> "..") Then
        e.Path = Path
        e.ShortName = sn
        e.LongName = ShortName(b, o, True)
        e.LfnOK = True
        If st.Active Then
          If (st.NextSeq = 0) And (st.Check = SfnChecksum(b, o)) Then e.LongName = st.Name Else e.LfnOK = False
        End If
        e.Attr = a
        e.Size = U32(b, (o + 28))
        fc = U16(b, (o + 26))
        If FatVols(v).FatType = 32 Then fc = (fc + (U16(b, (o + 20)) * 65536))
        e.FirstCluster = fc
        e.Modified = DateTimeText(U16(b, (o + 24)), U16(b, (o + 22)), -1)
        e.Created = DateTimeText(U16(b, (o + 16)), U16(b, (o + 14)), b(o + 13))
        e.Pos = (BasePos + o)
        If FatEntryCount > UBound(FatEntries) Then ReDim Preserve FatEntries(0 To ((FatEntryCount * 2) + 63))
        FatEntries(FatEntryCount) = e
        FatEntryCount = (FatEntryCount + 1)
        If ((a And ATTR_DIRECTORY) <> 0) And (fc >= 2) Then
          If qn > UBound(qc) Then
            ReDim Preserve qc(0 To ((qn * 2) + 63))
            ReDim Preserve qp(0 To ((qn * 2) + 63))
          End If
          qc(qn) = fc
          If Path = "\" Then qp(qn) = ("\" & e.LongName) Else qp(qn) = (Path & "\" & e.LongName)
          qn = (qn + 1)
        End If
      End If
      st.Active = False
    End If
  Next k
End Function

'The folder a data cluster belongs to ("" when it is not a folder's), and the cluster before it in the
'folder's chain (0 = none, or not known).
Private Function DirPathOf(ByVal v As Long, ByVal Cluster As Long, Optional Prev As Long) As String
  Dim b() As Byte, s As String, t As Long
  Prev = 0
  If DirMapDone(v) = False Then Call FatWalk(v)
  On Error Resume Next
  s = DirMap((CStr(v) & ":" & CStr(Cluster)))
  On Error GoTo 0
  t = InStr(s, vbTab)
  If t > 0 Then
    DirPathOf = Left$(s, (t - 1))
    Prev = CLng(Mid$(s, (t + 1)))
  End If
  If (Len(DirPathOf) = 0) And (DirMapFull(v) = False) Then
    'Not walked that far: a folder's first cluster starts with its "." entry.
    If ReadBytes(FatClusterPos(v, Cluster), 32, b) Then
      If (b(0) = &H2E) And (b(1) = &H20) And ((b(11) And ATTR_DIRECTORY) <> 0) Then DirPathOf = "(a folder)"
    End If
  End If
End Function

'--- Describing ---

'The FAT structure that holds a byte: False outside every FAT volume.
Public Function FatDescribe(ByVal Pos As Currency, Info As STRUCT_INFO) As Boolean
  Dim v As Long, rel As Currency, sec As Long, c As Long, p As String, rootStart As Long, pc As Long
  v = FatVolumeAt(Pos)
  If v < 0 Then Exit Function
  FatDescribe = True
  With FatVols(v)
    rel = (Pos - .Start)
    sec = CLng(DivFloor(rel, .Bps))
    rootStart = (.Reserved + (.NumFats * .FatSize))
    If sec = 0 Then
      DescribeBoot v, 0, Info
    ElseIf (.FatType = 32) And (.FsInfo > 0) And (sec = .FsInfo) Then
      DescribeFsInfo v, sec, Info
    ElseIf (.FatType = 32) And (.BackupBoot > 0) And (sec = .BackupBoot) Then
      DescribeBoot v, sec, Info
    ElseIf (.FatType = 32) And (.BackupBoot > 0) And (.FsInfo > 0) And (sec = (.BackupBoot + .FsInfo)) Then
      DescribeFsInfo v, sec, Info
    ElseIf (sec >= .Reserved) And (sec < rootStart) Then
      DescribeFatSector v, sec, Info
    ElseIf (sec >= rootStart) And (sec < .FirstData) Then
      DescribeDirEntry v, (.Start + (CCur(rootStart) * .Bps)), (.RootDirSectors * .Bps), "\", 0, 0, Pos, Info
    ElseIf sec < .Reserved Then
      Info.Title = (FatName(v) & " reserved sector")
      Info.Where = VolWhere(v, sec)
      Info.Start = (.Start + (CCur(sec) * .Bps))
      Info.Length = .Bps
    Else
      c = FatClusterAt(v, Pos)
      If c < 0 Then
        Info.Title = (FatName(v) & ": past the last cluster")
        Info.Where = VolWhere(v, sec)
        Info.Start = (.Start + (CCur(sec) * .Bps))
        Info.Length = .Bps
      Else
        p = DirPathOf(v, c, pc)
        If Len(p) > 0 Then
          DescribeDirEntry v, FatClusterPos(v, c), .ClusterBytes, p, c, pc, Pos, Info
        Else
          DescribeCluster v, c, sec, Info
        End If
      End If
    End If
  End With
End Function

Private Function FatName(ByVal v As Long) As String
  FatName = ("FAT" & CStr(FatVols(v).FatType))
End Function

'"Volume sector 0 = disk sector 2 048" on a disk; "Sector 0" in a volume or an image of one.
Private Function VolWhere(ByVal v As Long, ByVal Sector As Long) As String
  Dim ds As Currency
  With FatVols(v)
    If .OnDisk Then
      ds = DivFloor((.Start + (CCur(Sector) * .Bps)), FReader.SectorSize)
      VolWhere = ("Volume sector " & NumText(Sector) & " = disk sector " & NumText(ds))
    Else
      VolWhere = ("Sector " & NumText(Sector))
    End If
  End With
End Function

Private Sub Add(Info As STRUCT_INFO, ByVal v As Long, ByVal Pos As Currency, ByVal Length As Long, ByVal Name As String, ByVal Value As String)
  StructAddAt Info, Pos, Length, Name, Value, FatVols(v).Bps
End Sub

'The boot sector (Sector 0) or its backup.
Private Sub DescribeBoot(ByVal v As Long, ByVal Sector As Long, Info As STRUCT_INFO)
  Dim b() As Byte, m() As Byte, p As Currency, i As Long, d As Long, t As String
  With FatVols(v)
    p = (.Start + (CCur(Sector) * .Bps))
    Info.Start = p
    Info.Length = .Bps
    Info.Where = VolWhere(v, Sector)
    If Sector = 0 Then Info.Title = (FatName(v) & " boot sector") Else Info.Title = (FatName(v) & " backup boot sector")
    If ReadBytes(p, .Bps, b) = False Then
      Info.Title = (Info.Title & " (could not be read)")
      Exit Sub
    End If
    If Sector > 0 Then
      d = -1
      If ReadBytes(.Start, .Bps, m) Then
        For i = 0 To (.Bps - 1)
          If b(i) <> m(i) Then
            d = i
            Exit For
          End If
        Next i
        Add Info, v, p, 0, "Compared with sector 0", IIf(d < 0, "the same", ("differs at " & Hex3(d)))
        StructSetCheck Info, (d < 0), ""
        If d >= 0 Then Info.Fields(Info.FieldCount - 1).CheckText = "differs"
      End If
    End If
    Add Info, v, p, 3, "Jump", HexBytes(b, 0, 3)
    Add Info, v, (p + 3), 8, "OEM name", AsciiText(b, 3, 8)
    Add Info, v, (p + &HB), 2, "Bytes per sector", NumText(U16(b, &HB))
    Add Info, v, (p + &HD), 1, "Sectors per cluster", (CStr(b(&HD)) & " (" & SizeText(CCur(b(&HD)) * U16(b, &HB)) & ")")
    Add Info, v, (p + &HE), 2, "Reserved sectors", NumText(U16(b, &HE))
    Add Info, v, (p + &H10), 1, "Number of FATs", CStr(b(&H10))
    Add Info, v, (p + &H11), 2, "Root entries", NumText(U16(b, &H11))
    Add Info, v, (p + &H13), 2, "Total sectors (16)", NumText(U16(b, &H13))
    Add Info, v, (p + &H15), 1, "Media", Hex2(b(&H15))
    Add Info, v, (p + &H16), 2, "FAT size (16)", NumText(U16(b, &H16))
    Add Info, v, (p + &H18), 2, "Sectors per track", NumText(U16(b, &H18))
    Add Info, v, (p + &H1A), 2, "Heads", NumText(U16(b, &H1A))
    Add Info, v, (p + &H1C), 4, "Hidden sectors", NumText(U32(b, &H1C))
    'In a logical partition Windows counts from the partition's EBR (run de-t15-8: 128 in the first logical
    'partition, whose EBR is the extended partition's first sector), as the EBR's own entry does.
    If .OnDisk Then
      If .EbrSector > 0 Then
        StructSetCheck Info, ((U32(b, &H1C) = .StartSector) Or (U32(b, &H1C) = (.StartSector - .EbrSector))), ("the volume starts at " & NumText(.StartSector) & ", " & NumText(.StartSector - .EbrSector) & " after its EBR")
      Else
        StructSetCheck Info, (U32(b, &H1C) = .StartSector), ("the volume starts at " & NumText(.StartSector))
      End If
    End If
    Add Info, v, (p + &H20), 4, "Total sectors (32)", NumText(U32(b, &H20))
    If .FatType = 32 Then
      Add Info, v, (p + &H24), 4, "FAT size (32)", NumText(U32(b, &H24))
      Add Info, v, (p + &H28), 2, "Flags", HexBytesRev(b, &H28, 2)
      Add Info, v, (p + &H2A), 2, "Version", (CStr(b(&H2B)) & "." & CStr(b(&H2A)))
      Add Info, v, (p + &H2C), 4, "Root cluster", NumText(U32(b, &H2C))
      If (.RootCluster >= 2) And (.RootCluster < (.ClusterCount + 2)) Then Info.Fields(Info.FieldCount - 1).JumpPos = FatClusterPos(v, .RootCluster)
      Add Info, v, (p + &H30), 2, "FSInfo sector", NumText(U16(b, &H30))
      If .FsInfo > 0 Then Info.Fields(Info.FieldCount - 1).JumpPos = (.Start + (CCur(Sector + .FsInfo) * .Bps))
      Add Info, v, (p + &H32), 2, "Backup boot sector", NumText(U16(b, &H32))
      If (.BackupBoot > 0) And (Sector = 0) Then Info.Fields(Info.FieldCount - 1).JumpPos = (.Start + (CCur(.BackupBoot) * .Bps))
      Add Info, v, (p + &H34), 12, "Reserved", "12 bytes"
      i = &H40
    Else
      i = &H24
    End If
    Add Info, v, (p + i), 1, "Drive number", Hex2(b(i))
    Add Info, v, (p + i + 1), 1, "Reserved", Hex2(b(i + 1))
    Add Info, v, (p + i + 2), 1, "Extended boot signature", Hex2(b(i + 2))
    Add Info, v, (p + i + 3), 4, "Volume serial number", (HexBytesRev(b, (i + 5), 2) & "-" & HexBytesRev(b, (i + 3), 2))
    Add Info, v, (p + i + 7), 11, "Volume label", RTrim$(AsciiText(b, (i + 7), 11))
    t = RTrim$(AsciiText(b, (i + 18), 8))
    Add Info, v, (p + i + 18), 8, "File system type", t
    Add Info, v, (p + i + 26), (510 - (i + 26)), "Boot code", (NumText(510 - (i + 26)) & " bytes")
    Add Info, v, (p + 510), 2, "Signature", (Hex2(b(510)) & " " & Hex2(b(511)))
    StructSetCheck Info, ((b(510) = &H55) And (b(511) = &HAA)), "should be 55 AA"
  End With
End Sub

Private Sub DescribeFsInfo(ByVal v As Long, ByVal Sector As Long, Info As STRUCT_INFO)
  Dim b() As Byte, p As Currency, x As Currency
  With FatVols(v)
    p = (.Start + (CCur(Sector) * .Bps))
    Info.Start = p
    Info.Length = .Bps
    Info.Where = VolWhere(v, Sector)
    If Sector = .FsInfo Then Info.Title = "FAT32 FSInfo sector" Else Info.Title = "FAT32 FSInfo sector (backup)"
    If ReadBytes(p, .Bps, b) = False Then
      Info.Title = (Info.Title & " (could not be read)")
      Exit Sub
    End If
    Add Info, v, p, 4, "Lead signature", AsciiText(b, 0, 4)
    StructSetCheck Info, (AsciiText(b, 0, 4) = "RRaA"), "should be RRaA"
    Add Info, v, (p + 4), 480, "Reserved", "480 bytes"
    Add Info, v, (p + &H1E4), 4, "Struct signature", AsciiText(b, &H1E4, 4)
    StructSetCheck Info, (AsciiText(b, &H1E4, 4) = "rrAa"), "should be rrAa"
    x = U32(b, &H1E8)
    If x = 4294967295@ Then Add Info, v, (p + &H1E8), 4, "Free clusters", "unknown" Else Add Info, v, (p + &H1E8), 4, "Free clusters", NumText(x)
    x = U32(b, &H1EC)
    If x = 4294967295@ Then
      Add Info, v, (p + &H1EC), 4, "Next free cluster", "unknown"
    Else
      Add Info, v, (p + &H1EC), 4, "Next free cluster", NumText(x)
      If (x >= 2) And (x < (.ClusterCount + 2)) Then Info.Fields(Info.FieldCount - 1).JumpPos = FatEntryPos(v, 0, CLng(x))
    End If
    Add Info, v, (p + &H1F0), 12, "Reserved", "12 bytes"
    Add Info, v, (p + &H1FC), 4, "Trail signature", HexBytes(b, &H1FC, 4)
    StructSetCheck Info, ((b(&H1FC) = 0) And (b(&H1FD) = 0) And (b(&H1FE) = &H55) And (b(&H1FF) = &HAA)), "should be 00 00 55 AA"
  End With
End Sub

'One sector of a FAT: the entries that start in it.
Private Sub DescribeFatSector(ByVal v As Long, ByVal Sector As Long, Info As STRUCT_INFO)
  Dim cp As Long, idx As Long, a As Currency, z As Currency, c As Long, x As Long, nm As String, last As Long
  Dim t As String
  With FatVols(v)
    cp = ((Sector - .Reserved) \ .FatSize)
    idx = ((Sector - .Reserved) Mod .FatSize)
    Info.Start = (.Start + (CCur(Sector) * .Bps))
    Info.Length = .Bps
    Info.Title = ("FAT " & CStr(cp + 1) & " of " & CStr(.NumFats) & ", sector " & NumText(idx + 1) & " of " & NumText(.FatSize))
    Info.Where = VolWhere(v, Sector)
    a = (CCur(idx) * .Bps)
    z = (a + .Bps)
    Select Case .FatType
      Case 12: c = CLng(Int(((CDbl(a) * 2) + 2) / 3))
      Case 16: c = CLng(a / 2)
      Case Else: c = CLng(a / 4)
    End Select
    last = (.ClusterCount + 1)
    Do While c <= last
      If EntryOffset(v, c) >= z Then Exit Do
      x = FatValue(v, cp, c)
      If c = 0 Then
        nm = "Entry 0 (media)"
      ElseIf c = 1 Then
        nm = "Entry 1"
      Else
        nm = ("Cluster " & NumText(c))
      End If
      If c < 2 Then
        If x < 0 Then t = "(could not be read)" Else t = HexText(x)
        Add Info, v, FatEntryPos(v, cp, c), IIf(.FatType = 32, 4, 2), nm, t
      Else
        Add Info, v, FatEntryPos(v, cp, c), IIf(.FatType = 32, 4, 2), nm, FatValueText(v, x)
        If (x >= 2) And (x <= last) Then Info.Fields(Info.FieldCount - 1).JumpPos = FatEntryPos(v, cp, x)
      End If
      c = (c + 1)
    Loop
  End With
End Sub

'A data cluster that is not a folder's.
Private Sub DescribeCluster(ByVal v As Long, ByVal c As Long, ByVal Sector As Long, Info As STRUCT_INFO)
  Dim x As Long, p As Currency
  p = FatClusterPos(v, c)
  x = FatValue(v, 0, c)
  Info.Start = p
  Info.Length = FatVols(v).ClusterBytes
  If x = 0 Then Info.Title = ("Cluster " & NumText(c) & " (free)") Else Info.Title = ("Cluster " & NumText(c) & " (file data)")
  Info.Where = VolWhere(v, Sector)
  Add Info, v, p, 0, "FAT entry", FatValueText(v, x)
  Info.Fields(Info.FieldCount - 1).JumpPos = FatEntryPos(v, 0, c)
  If (x >= 2) And (x < (FatVols(v).ClusterCount + 2)) Then
    Add Info, v, p, 0, "Next cluster", NumText(x)
    Info.Fields(Info.FieldCount - 1).JumpPos = FatClusterPos(v, x)
  End If
End Sub

'The directory entry at Pos, with the long name entries in front of it, in a block of a folder: the fixed
'root, or a cluster. A set of entries may begin in the folder's cluster before (Prev) or end in the one
'after: those are read too, so that the entries are one list with each one's own position (ep).
Private Sub DescribeDirEntry(ByVal v As Long, ByVal BlockPos As Currency, ByVal BlockBytes As Long, ByVal Path As String, ByVal Cluster As Long, ByVal Prev As Long, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, k As Long, n As Long, s As Long, f As Long, a As Long, j As Long, o As Long, nm As String
  Dim chk As Long, fc As Long, p As Currency, t As String, sn As String, ln As String, ep() As Currency
  Dim cur() As Byte, pb() As Byte, nb() As Byte, np As Long, nn As Long, nx As Long, i As Long, cc As Long
  If ReadBytes(BlockPos, BlockBytes, cur) = False Then
    Info.Title = "Folder (could not be read)"
    Info.Start = (BlockPos + (CCur(CLng(Int(CDbl(Pos - BlockPos) / 32))) * 32))
    Info.Length = 32
    Exit Sub
  End If
  If Cluster > 0 Then
    If Prev >= 2 Then
      If ReadBytes(FatClusterPos(v, Prev), BlockBytes, pb) Then np = (BlockBytes \ 32)
    End If
    nx = FatNext(v, Cluster)
    If nx >= 2 Then
      If ReadBytes(FatClusterPos(v, nx), BlockBytes, nb) Then nn = (BlockBytes \ 32)
    End If
  End If
  n = ((np + (BlockBytes \ 32)) + nn)
  ReDim b(0 To ((n * 32) - 1))
  ReDim ep(0 To (n - 1))
  If np > 0 Then FT_CopyMemory b(0), pb(0), BlockBytes
  FT_CopyMemory b(np * 32), cur(0), BlockBytes
  If nn > 0 Then FT_CopyMemory b((np * 32) + BlockBytes), nb(0), BlockBytes
  For i = 0 To (n - 1)
    If i < np Then
      ep(i) = (FatClusterPos(v, Prev) + (CCur(i) * 32))
    ElseIf i < (n - nn) Then
      ep(i) = (BlockPos + (CCur(i - np) * 32))
    Else
      ep(i) = (FatClusterPos(v, nx) + (CCur(i - (n - nn)) * 32))
    End If
  Next i
  k = (np + CLng(Int(CDbl(Pos - BlockPos) / 32)))
  'The short entry: this one, or after the long name entries this one starts.
  s = k
  Do While (s < n)
    a = b((s * 32) + 11)
    If ((a And &H3F) <> ATTR_LFN) Or (b(s * 32) = 0) Then Exit Do
    s = (s + 1)
  Loop
  If s >= n Then s = k
  'The long name entries in front of it.
  j = s
  Do While j > 0
    If (b(((j - 1) * 32) + 11) And &H3F) <> ATTR_LFN Then Exit Do
    If b((j - 1) * 32) = 0 Then Exit Do
    j = (j - 1)
  Loop
  If k < j Then
    j = k
    s = k
  End If
  'The structure is named by its short entry (Start), whichever of its entries the cursor is on.
  Info.Start = ep(s)
  Info.Length = 32
  If Cluster > 0 Then
    cc = FatClusterAt(v, ep(s))
    Info.Where = (VolWhere(v, CLng(DivFloor((ep(s) - FatVols(v).Start), FatVols(v).Bps))) & ", entry " & NumText(CLng((ep(s) - FatClusterPos(v, cc)) / 32)) & " in cluster " & NumText(cc))
  Else
    Info.Where = (VolWhere(v, CLng(DivFloor((ep(s) - FatVols(v).Start), FatVols(v).Bps))) & ", entry " & NumText(s) & " of the root folder")
  End If
  o = (s * 32)
  f = b(o)
  a = b(o + 11)
  If f = 0 Then
    Info.Title = ("Unused entry in " & Path & " (the folder ends here)")
    Add Info, v, ep(s), 32, "Unused", "first byte 00"
    Exit Sub
  End If
  chk = SfnChecksum(b, o)
  For k = j To (s - 1)
    p = ep(k)
    t = LfnPart(b, (k * 32))
    nm = ("Long name " & CStr(b(k * 32) And &H1F))
    If b(k * 32) = &HE5 Then
      nm = (nm & " (deleted)")
    ElseIf (b(k * 32) And &H40) <> 0 Then
      nm = (nm & " (last)")
    End If
    Add Info, v, p, 32, nm, t
    StructSetCheck Info, (b((k * 32) + 13) = chk), ("checksum " & Hex2(b((k * 32) + 13)) & ", short name gives " & Hex2(chk))
    ln = (t & ln)
  Next k
  sn = ShortName(b, o, False)
  If Len(ln) = 0 Then ln = ShortName(b, o, True)
  If f = &HE5 Then
    Info.Title = ("Deleted entry in " & Path & ": " & ln)
  ElseIf ((a And ATTR_VOLUME) <> 0) And ((a And ATTR_DIRECTORY) = 0) And ((a And &H3F) <> ATTR_LFN) Then
    Info.Title = ("Volume label: " & RTrim$(AsciiText(b, o, 11)))
  ElseIf (a And ATTR_DIRECTORY) <> 0 Then
    Info.Title = ("Folder " & ln & " in " & Path)
  Else
    Info.Title = ("File " & ln & " in " & Path)
  End If
  p = ep(s)
  Add Info, v, p, 11, "Short name", sn
  Add Info, v, (p + 11), 1, "Attributes", (Hex2(a) & AttrText(a))
  Add Info, v, (p + 12), 1, "Case flags", (Hex2(b(o + 12)) & CaseText(b(o + 12)))
  Add Info, v, (p + 13), 5, "Created", DateTimeText(U16(b, (o + 16)), U16(b, (o + 14)), b(o + 13))
  Add Info, v, (p + 18), 2, "Accessed", DateTimeText(U16(b, (o + 18)), -1, -1)
  If FatVols(v).FatType = 32 Then
    Add Info, v, (p + 20), 2, "First cluster (high)", NumText(U16(b, (o + 20)))
  Else
    Add Info, v, (p + 20), 2, "Reserved", HexBytesRev(b, (o + 20), 2)
  End If
  Add Info, v, (p + 22), 4, "Modified", DateTimeText(U16(b, (o + 24)), U16(b, (o + 22)), -1)
  fc = U16(b, (o + 26))
  If FatVols(v).FatType = 32 Then fc = (fc + (U16(b, (o + 20)) * 65536))
  Add Info, v, (p + 26), 2, "First cluster", NumText(fc)
  If (fc >= 2) And (fc < (FatVols(v).ClusterCount + 2)) Then
    Info.Fields(Info.FieldCount - 1).JumpPos = FatClusterPos(v, fc)
  ElseIf (fc = 0) And (sn = "..") Then
    If FatVols(v).FatType = 32 Then
      Info.Fields(Info.FieldCount - 1).JumpPos = FatClusterPos(v, FatVols(v).RootCluster)
    Else
      Info.Fields(Info.FieldCount - 1).JumpPos = (FatVols(v).Start + (CCur(FatVols(v).Reserved + (FatVols(v).NumFats * FatVols(v).FatSize)) * FatVols(v).Bps))
    End If
  End If
  Add Info, v, (p + 28), 4, "Size", (NumText(U32(b, (o + 28))) & " bytes")
End Sub

'--- Names, times, numbers ---

'The 8.3 name ("README.TXT"); WithCase: its case flags applied (as Windows shows a name without long
'name entries).
Private Function ShortName(b() As Byte, ByVal o As Long, ByVal WithCase As Boolean) As String
  Dim nm As String, ex As String
  nm = RTrim$(AsciiText(b, o, 8))
  ex = RTrim$(AsciiText(b, (o + 8), 3))
  If b(o) = 5 Then nm = (Chr$(&HE5) & Mid$(nm, 2))
  If b(o) = &HE5 Then nm = ("?" & Mid$(nm, 2))
  If WithCase Then
    If (b(o + 12) And &H8) <> 0 Then nm = LCase$(nm)
    If (b(o + 12) And &H10) <> 0 Then ex = LCase$(ex)
  End If
  If Len(ex) > 0 Then ShortName = (nm & "." & ex) Else ShortName = nm
End Function

Private Function SfnChecksum(b() As Byte, ByVal o As Long) As Long
  Dim i As Long, s As Long
  For i = 0 To 10
    s = ((((s And 1) * 128) + (s \ 2)) + b(o + i)) And &HFF
  Next i
  SfnChecksum = s
End Function

'The 13 characters of a long name entry, up to its end mark.
Private Function LfnPart(b() As Byte, ByVal o As Long) As String
  Dim offs As Variant, i As Long, ch As Long, s As String
  offs = Array(1, 3, 5, 7, 9, 14, 16, 18, 20, 22, 24, 28, 30)
  For i = 0 To 12
    ch = (b(o + offs(i)) + (b(o + offs(i) + 1) * 256&))
    If (ch = 0) Or (ch = &HFFFF&) Then Exit For
    s = (s & ChrW$(ch))
  Next i
  LfnPart = s
End Function

Private Function AttrText(ByVal a As Long) As String
  Dim s As String
  If (a And &H3F) = ATTR_LFN Then
    AttrText = " (long name)"
    Exit Function
  End If
  If (a And ATTR_READONLY) <> 0 Then s = (s & ", read-only")
  If (a And ATTR_HIDDEN) <> 0 Then s = (s & ", hidden")
  If (a And ATTR_SYSTEM) <> 0 Then s = (s & ", system")
  If (a And ATTR_VOLUME) <> 0 Then s = (s & ", volume label")
  If (a And ATTR_DIRECTORY) <> 0 Then s = (s & ", folder")
  If (a And ATTR_ARCHIVE) <> 0 Then s = (s & ", archive")
  If Len(s) > 0 Then AttrText = (" (" & Mid$(s, 3) & ")")
End Function

Private Function CaseText(ByVal x As Long) As String
  Dim s As String
  If (x And &H8) <> 0 Then s = (s & ", name lower case")
  If (x And &H10) <> 0 Then s = (s & ", extension lower case")
  If Len(s) > 0 Then CaseText = (" (" & Mid$(s, 3) & ")")
End Function

'"2026-12-17 14:03:22", with Tenths (0-199, hundredths of a second) "...:23.45"; Time -1 = the date alone.
Private Function DateTimeText(ByVal D As Long, ByVal T As Long, ByVal Tenths As Long) As String
  Dim s As String, sec As Long
  If D = 0 Then
    DateTimeText = "none"
    Exit Function
  End If
  s = (CStr(1980 + (D \ 512)) & "-" & Format$(((D \ 32) And 15), "00") & "-" & Format$((D And 31), "00"))
  If T >= 0 Then
    sec = ((T And 31) * 2)
    If Tenths >= 0 Then sec = (sec + (Tenths \ 100))
    s = (s & " " & Format$((T \ 2048), "00") & ":" & Format$(((T \ 32) And 63), "00") & ":" & Format$(sec, "00"))
    If Tenths >= 0 Then s = (s & "." & Format$((Tenths Mod 100), "00"))
  End If
  DateTimeText = s
End Function

Private Function U16(b() As Byte, ByVal o As Long) As Long
  U16 = (b(o) + (b(o + 1) * 256&))
End Function

Private Function U32(b() As Byte, ByVal o As Long) As Currency
  U32 = (((CCur(b(o)) + (CCur(b(o + 1)) * 256)) + (CCur(b(o + 2)) * 65536)) + (CCur(b(o + 3)) * 16777216))
End Function

Private Function SLong32(b() As Byte, ByVal o As Long) As Long
  Dim x As Long
  x = ((b(o) Or (b(o + 1) * 256&)) Or (b(o + 2) * 65536))
  x = (x Or ((b(o + 3) And &H7F) * 16777216))
  If (b(o + 3) And &H80) <> 0 Then x = (x Or &H80000000)
  SLong32 = x
End Function

Private Function AsciiText(b() As Byte, ByVal o As Long, ByVal n As Long) As String
  Dim i As Long, s As String
  For i = 0 To (n - 1)
    If b(o + i) >= 32 Then s = (s & Chr$(b(o + i))) Else s = (s & ".")
  Next i
  AsciiText = s
End Function

Private Function Hex2(ByVal x As Long) As String
  Hex2 = Right$(("0" & Hex$(x)), 2)
End Function

Private Function Hex3(ByVal x As Long) As String
  Hex3 = Right$(("00" & Hex$(x)), 3)
End Function

Private Function HexBytes(b() As Byte, ByVal o As Long, ByVal n As Long) As String
  Dim i As Long, s As String
  For i = 0 To (n - 1)
    s = (s & " " & Hex2(b(o + i)))
  Next i
  HexBytes = Mid$(s, 2)
End Function

Private Function HexBytesRev(b() As Byte, ByVal o As Long, ByVal n As Long) As String
  Dim i As Long, s As String
  For i = (n - 1) To 0 Step -1
    s = (s & Hex2(b(o + i)))
  Next i
  HexBytesRev = s
End Function

Private Function DivFloor(ByVal Value As Currency, ByVal Divisor As Long) As Currency
  Dim q As Currency
  q = Int(CDbl(Value) / CDbl(Divisor))
  If (q * Divisor) > Value Then q = (q - 1)
  If ((q + 1) * Divisor) <= Value Then q = (q + 1)
  DivFloor = q
End Function

'--- Reading ---

'n bytes from Pos (any alignment): the sectors around them are read. False when one could not be read.
Private Function ReadBytes(ByVal Pos As Currency, ByVal n As Long, b() As Byte) As Boolean
  Dim ss As Long, first As Currency, skip As Long, cnt As Long, buf() As Byte, e() As Long, i As Long
  If (FReader Is Nothing) Or (n <= 0) Then Exit Function
  ss = FReader.SectorSize
  first = DivFloor(Pos, ss)
  skip = CLng(Pos - (first * ss))
  cnt = (((skip + n) + (ss - 1)) \ ss)
  If FReader.ReadSectors(first, cnt, buf, e) <> cnt Then Exit Function
  For i = 0 To (cnt - 1)
    If e(i) <> 0 Then Exit Function
  Next i
  ReDim b(0 To (n - 1))
  FT_CopyMemory b(0), buf(skip), n
  ReadBytes = True
End Function

'Bytes of a FAT through a cache of one block, so that following a chain reads each block once.
Private Function CachedBytes(ByVal Pos As Currency, ByVal n As Long, b() As Byte) As Boolean
  Dim bs As Currency, ln As Currency
  If (FCacheStart < 0) Or (Pos < FCacheStart) Or ((Pos + n) > (FCacheStart + FCacheLen)) Then
    bs = (DivFloor(Pos, CACHE_BYTES) * CACHE_BYTES)
    ln = CACHE_BYTES
    If (bs + ln) > FReader.Size Then ln = (FReader.Size - bs)
    FCacheStart = -1
    If (ln < n) Or (ReadBytes(bs, CLng(ln), FCache) = False) Then
      CachedBytes = ReadBytes(Pos, n, b)
      Exit Function
    End If
    FCacheStart = bs
    FCacheLen = CLng(ln)
    If (Pos + n) > (FCacheStart + FCacheLen) Then
      CachedBytes = ReadBytes(Pos, n, b)
      Exit Function
    End If
  End If
  ReDim b(0 To (n - 1))
  FT_CopyMemory b(0), FCache(CLng(Pos - FCacheStart)), n
  CachedBytes = True
End Function
