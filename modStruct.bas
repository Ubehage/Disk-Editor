Attribute VB_Name = "modStruct"
Option Explicit

'The partition tables of a disk (WORKPLAN T1.4): the MBR and the chain of extended boot records (EBRs),
'and the GPT (protective MBR, header, entries, backup header and backup entries, with their CRC32s
'checked). LoadLayout reads where they are, once per source; DescribeAt gives the structure that holds a
'byte, field by field, for the Structure panel and for the test program (tools/readtest). A file is read
'as a disk image; a volume has no partition table. Only reads.

Public Const CHECK_NONE As Long = 0
Public Const CHECK_OK As Long = 1
Public Const CHECK_FAILED As Long = 2

Public Type STRUCT_FIELD
  Pos As Currency          'its first byte in the source
  Length As Long
  Offset As Long           'its first byte within its sector (shown in the panel, as the hex view's columns)
  Name As String
  Value As String
  Check As Long
  CheckText As String      '"OK", or what is wrong
  JumpPos As Currency      'the byte a double click goes to (a partition's start, the next cluster); -1 = none
End Type

Public Type STRUCT_INFO
  Title As String
  Where As String
  Start As Currency        'the structure's bytes: Start .. Start + Length - 1
  Length As Long
  FieldCount As Long
  Fields() As STRUCT_FIELD
End Type

Public PanelInfo As STRUCT_INFO   'what the Structure panel shows (frmMain sets it, StructView.ShowInfo reads it)

Private Type EBR_LINK
  Sector As Currency
  Number As Long           'its place in the chain: 1, 2, ... (not Windows' partition number: in the VM the first logical
                           'partition after two primary ones was number 3; T1.4 run de-t14-1)
End Type

Private Type GPT_COPY
  Valid As Boolean         '"EFI PART" found
  HeaderLBA As Currency
  BackupLBA As Currency
  EntriesLBA As Currency
  EntryCount As Long
  EntrySize As Long
  HeaderCrcFound As Long
  HeaderCrcComputed As Long
  HeaderCrcDone As Boolean
  EntriesCrcFound As Long
  EntriesCrcComputed As Long
  EntriesCrcDone As Boolean
End Type

Private Const MAX_EBRS As Long = 256
Private Const MAX_ENTRY_BYTES As Long = 4194304   'a GPT entry array larger than this is not read for its CRC

Private LReader As DiskReader
Private LSectorSize As Long
Private LHasMbr As Boolean
Private LWholeVolume As Boolean      'a volume, or an image of one: no partition table
Private LExtStart As Currency
Private LEbr() As EBR_LINK
Private LEbrCount As Long
Private LGpt(0 To 1) As GPT_COPY     '0 = primary, 1 = backup
Private CrcTable(0 To 255) As Long
Private CrcReady As Boolean

'--- The layout of a source ---

'Finds the partition tables of an open source (a disk, or a file as a disk image), and the FAT volumes
'(modFat) and exFAT volumes (modExFat) on its partitions. A volume, or a source whose sector 0 is a FAT or
'exFAT boot sector (an image of a volume, a floppy), has no partition table: it is one volume from sector 0.
Public Sub LoadLayout(Reader As DiskReader)
  Dim b() As Byte, i As Long, t As Long, cur As Currency, nxt As Currency
  Set LReader = Reader
  LHasMbr = False
  LWholeVolume = False
  LExtStart = 0
  LEbrCount = 0
  ReDim LEbr(0 To 0)
  LGpt(0).Valid = False
  LGpt(1).Valid = False
  FatClear Reader
  ExClear Reader
  If Reader Is Nothing Then Exit Sub
  If Reader.IsOpen = False Then
    Set LReader = Nothing
    Exit Sub
  End If
  LSectorSize = Reader.SectorSize
  If ReadSector(0, b) = False Then Exit Sub
  If (Reader.Kind = skVolume) Or IsFatBoot(b) Or IsExFatBoot(b) Then
    LWholeVolume = True
    TryVolume 0, False, 0
    Exit Sub
  End If
  LHasMbr = ((b(510) = &H55) And (b(511) = &HAA))
  If LHasMbr Then
    For i = 0 To 3
      t = b(&H1BE + (i * 16) + 4)
      If (t = &H5) Or (t = &HF) Or (t = &H85) Then
        LExtStart = ULong(b, (&H1BE + (i * 16) + 8))
        Exit For
      End If
    Next i
  End If
  'The chain of EBRs: each one's first entry is a logical partition (relative to the EBR), its second
  'entry the next EBR (relative to the extended partition's start).
  cur = LExtStart
  Do While (cur > 0) And (cur < Reader.SectorCount) And (LEbrCount < MAX_EBRS)
    If ReadSector(cur, b) = False Then Exit Do
    If (b(510) <> &H55) Or (b(511) <> &HAA) Then Exit Do
    ReDim Preserve LEbr(0 To LEbrCount)
    LEbr(LEbrCount).Sector = cur
    LEbr(LEbrCount).Number = (1 + LEbrCount)
    LEbrCount = (LEbrCount + 1)
    nxt = ULong(b, (&H1CE + 8))
    If (b(&H1CE + 4) = 0) Or (nxt = 0) Then Exit Do
    cur = (LExtStart + nxt)
  Loop
  'The GPT: its header in sector 1, its backup where the header says (else in the last sector).
  LoadGpt 0, 1
  If LGpt(0).Valid Then
    LoadGpt 1, LGpt(0).BackupLBA
  Else
    LoadGpt 1, (Reader.SectorCount - 1)
  End If
  FindFatVolumes
End Sub

'A FAT (modFat) or exFAT (modExFat, WORKPLAN T1.6) volume at a sector of the source, when there is one.
Private Sub TryVolume(ByVal Sector As Currency, ByVal OnDisk As Boolean, ByVal EbrSector As Currency)
  If FatTryAdd(Sector, OnDisk, EbrSector) = False Then Call ExTryAdd(Sector, OnDisk, EbrSector)
End Sub

'The FAT and exFAT volumes at the partition starts: the MBR's primary entries, the logical partitions, the
'entries of the GPT (the primary copy, else the backup).
Private Sub FindFatVolumes()
  Dim b() As Byte, i As Long, t As Long, k As Long, o As Long, n As Long, cnt As Long
  If LHasMbr And (LayoutIsGpt = False) Then
    If ReadSector(0, b) Then
      For i = 0 To 3
        t = b(&H1BE + (i * 16) + 4)
        If (t <> 0) And (t <> &H5) And (t <> &HF) And (t <> &H85) And (t <> &HEE) Then TryVolume ULong(b, (&H1BE + (i * 16) + 8)), True, 0
      Next i
    End If
    For i = 0 To (LEbrCount - 1)
      If ReadSector(LEbr(i).Sector, b) Then
        If b(&H1BE + 4) <> 0 Then TryVolume (LEbr(i).Sector + ULong(b, (&H1BE + 8))), True, LEbr(i).Sector
      End If
    Next i
  End If
  For k = 0 To 1
    If LGpt(k).Valid And (LGpt(k).EntrySize >= 128) Then
      n = CLng(CCur(LGpt(k).EntryCount) * LGpt(k).EntrySize)
      If (n > 0) And (n <= MAX_ENTRY_BYTES) Then
        cnt = CLng(Int((CDbl(n) + (LSectorSize - 1)) / LSectorSize))
        If ReadSectorsOK(LGpt(k).EntriesLBA, cnt, b) Then
          For i = 0 To (LGpt(k).EntryCount - 1)
            o = (i * LGpt(k).EntrySize)
            If (ULong(b, o) <> 0) Or (ULong(b, (o + 4)) <> 0) Or (ULong(b, (o + 8)) <> 0) Or (ULong(b, (o + 12)) <> 0) Then
              TryVolume ULong64(b, (o + 32)), True, 0
            End If
          Next i
        End If
      End If
      Exit For
    End If
  Next k
End Sub

Public Property Get LayoutIsGpt() As Boolean
  LayoutIsGpt = (LGpt(0).Valid Or LGpt(1).Valid)
End Property

'The EBRs found: their sectors, for the test program.
Public Function EbrCount() As Long
  EbrCount = LEbrCount
End Function

Public Function EbrSector(ByVal Index As Long) As Currency
  EbrSector = LEbr(Index).Sector
End Function

'The GPT copies found (0 = primary, 1 = backup): where their header and entries are, for the test program.
Public Function GptValid(ByVal Copy As Long) As Boolean
  GptValid = LGpt(Copy).Valid
End Function

Public Function GptHeaderLBA(ByVal Copy As Long) As Currency
  GptHeaderLBA = LGpt(Copy).HeaderLBA
End Function

Public Function GptEntryPos(ByVal Copy As Long, ByVal Index As Long) As Currency
  GptEntryPos = ((LGpt(Copy).EntriesLBA * LSectorSize) + (CCur(Index) * LGpt(Copy).EntrySize))
End Function

Public Function GptEntryCount(ByVal Copy As Long) As Long
  GptEntryCount = LGpt(Copy).EntryCount
End Function

Private Sub LoadGpt(ByVal Copy As Long, ByVal Lba As Currency)
  Dim b() As Byte, hs As Long, n As Currency, e() As Byte, cnt As Long
  With LGpt(Copy)
    .Valid = False
    .HeaderCrcDone = False
    .EntriesCrcDone = False
    .HeaderLBA = Lba
    If (Lba < 1) Or (Lba >= LReader.SectorCount) Then Exit Sub
    If ReadSector(Lba, b) = False Then Exit Sub
    If AsciiAt(b, 0, 8) <> "EFI PART" Then Exit Sub
    .Valid = True
    .BackupLBA = ULong64(b, 32)
    .EntriesLBA = ULong64(b, 72)
    .EntryCount = CLng(ULong(b, 80))
    .EntrySize = CLng(ULong(b, 84))
    .HeaderCrcFound = SLong(b, 16)
    .EntriesCrcFound = SLong(b, 88)
    hs = CLng(ULong(b, 12))
    If (hs >= 92) And (hs <= LSectorSize) Then
      b(16) = 0
      b(17) = 0
      b(18) = 0
      b(19) = 0
      .HeaderCrcComputed = Crc32(b, 0, hs)
      .HeaderCrcDone = True
    End If
    n = (CCur(.EntryCount) * .EntrySize)
    If (n > 0) And (n <= MAX_ENTRY_BYTES) And (.EntrySize >= 128) Then
      cnt = CLng(Int((CDbl(n) + (LSectorSize - 1)) / LSectorSize))
      If ReadSectorsOK(.EntriesLBA, cnt, e) Then
        .EntriesCrcComputed = Crc32(e, 0, CLng(n))
        .EntriesCrcDone = True
      End If
    End If
  End With
End Sub

'--- The structure that holds a byte ---

'False when no partition table structure holds the byte (Info then has no fields).
Public Function DescribeAt(ByVal Pos As Currency, Info As STRUCT_INFO) As Boolean
  Dim sec As Currency, k As Long, i As Long, arrStart As Currency, arrLen As Currency
  Info.Title = ""
  Info.Where = ""
  Info.Start = 0
  Info.Length = 0
  Info.FieldCount = 0
  ReDim Info.Fields(0 To 0)
  If LReader Is Nothing Then Exit Function
  If LReader.IsOpen = False Then Exit Function
  sec = SectorOf(Pos)
  If (sec = 0) And (LWholeVolume = False) And (LHasMbr Or (LReader.Kind = skDisk)) Then
    DescribeMbr 0, -1, Info
    DescribeAt = True
    Exit Function
  End If
  For i = 0 To (LEbrCount - 1)
    If LEbr(i).Sector = sec Then
      DescribeMbr sec, i, Info
      DescribeAt = True
      Exit Function
    End If
  Next i
  For k = 0 To 1
    If LGpt(k).Valid Then
      If sec = LGpt(k).HeaderLBA Then
        DescribeGptHeader k, Info
        DescribeAt = True
        Exit Function
      End If
      arrStart = (LGpt(k).EntriesLBA * LSectorSize)
      arrLen = (CCur(LGpt(k).EntryCount) * LGpt(k).EntrySize)
      If (LGpt(k).EntrySize >= 128) And (Pos >= arrStart) And (Pos < (arrStart + arrLen)) Then
        DescribeGptEntry k, CLng(Int(CDbl(Pos - arrStart) / LGpt(k).EntrySize)), Info
        DescribeAt = True
        Exit Function
      End If
    End If
  Next k
  If FatDescribe(Pos, Info) Then
    DescribeAt = True
  Else
    DescribeAt = ExDescribe(Pos, Info)
  End If
End Function

'--- The file system volumes (FAT and exFAT together), for the cluster under the cursor and Go to ---
'Index 0 .. FatVolCount - 1 are modFat's volumes, the rest modExFat's.

Public Function FsVolumeCount() As Long
  FsVolumeCount = (FatVolCount + ExVolCount)
End Function

'The volume holding a byte, -1 = none.
Public Function FsVolumeAt(ByVal Pos As Currency) As Long
  Dim v As Long
  v = FatVolumeAt(Pos)
  If v < 0 Then
    v = ExVolumeAt(Pos)
    If v >= 0 Then v = (FatVolCount + v)
  End If
  FsVolumeAt = v
End Function

'The cluster holding a byte of a volume, -1 outside its data area.
Public Function FsClusterAt(ByVal Index As Long, ByVal Pos As Currency) As Long
  If Index < FatVolCount Then FsClusterAt = FatClusterAt(Index, Pos) Else FsClusterAt = ExClusterAt((Index - FatVolCount), Pos)
End Function

Public Function FsClusterPos(ByVal Index As Long, ByVal Cluster As Long) As Currency
  If Index < FatVolCount Then FsClusterPos = FatClusterPos(Index, Cluster) Else FsClusterPos = ExClusterPos((Index - FatVolCount), Cluster)
End Function

'A volume's last cluster (its first is 2).
Public Function FsLastCluster(ByVal Index As Long) As Long
  If Index < FatVolCount Then FsLastCluster = (FatVols(Index).ClusterCount + 1) Else FsLastCluster = (ExVols(Index - FatVolCount).ClusterCount + 1)
End Function

'The MBR (Ebr = -1) or an EBR (Ebr = its index in the chain).
Private Sub DescribeMbr(ByVal Sector As Currency, ByVal Ebr As Long, Info As STRUCT_INFO)
  Dim b() As Byte, i As Long, o As Long, base As Currency, p As String, t As Long, st As Currency, n As Currency
  Dim isGpt As Boolean, abs1 As Currency, isEmpty As Boolean, k As Long
  base = (Sector * LSectorSize)
  Info.Start = base
  Info.Length = LSectorSize
  Info.Where = ("Sector " & NumText(Sector))
  If ReadSector(Sector, b) = False Then
    Info.Title = "MBR (the sector could not be read)"
    Exit Sub
  End If
  For i = 0 To 3
    If b(&H1BE + (i * 16) + 4) = &HEE Then isGpt = True
  Next i
  If Ebr >= 0 Then
    Info.Title = ("EBR " & CStr(LEbr(Ebr).Number))
  ElseIf isGpt Then
    Info.Title = "Protective MBR (GPT disk)"
  ElseIf (b(510) = &H55) And (b(511) = &HAA) Then
    Info.Title = "MBR"
  Else
    Info.Title = "MBR (none: no boot signature)"
  End If
  If Ebr < 0 Then
    AddField Info, base, 0, 446, "Boot code", "446 bytes"
    AddField Info, base, &H1B8, 4, "Disk signature", HexBytesRev(b, &H1B8, 4)
  End If
  For i = 0 To 3
    o = (&H1BE + (i * 16))
    If Ebr < 0 Then
      p = ("Entry " & CStr(i + 1))
    ElseIf i = 0 Then
      p = ("Logical " & CStr(LEbr(Ebr).Number))
    ElseIf i = 1 Then
      p = "Next EBR"
    Else
      p = ("Entry " & CStr(i + 1))
    End If
    isEmpty = True
    For k = 0 To 15
      If b(o + k) <> 0 Then isEmpty = False
    Next k
    If isEmpty Then
      AddField Info, base, o, 16, p, "unused"
    Else
      t = b(o + 4)
      If b(o) = &H80 Then
        AddField Info, base, o, 1, (p & " status"), "80 active"
      ElseIf b(o) = 0 Then
        AddField Info, base, o, 1, (p & " status"), "00"
      Else
        AddField Info, base, o, 1, (p & " status"), (Hex2(b(o)) & " invalid")
      End If
      AddField Info, base, (o + 4), 1, (p & " type"), (Hex2(t) & " " & MbrTypeName(t))
      st = ULong(b, (o + 8))
      n = ULong(b, (o + 12))
      If Ebr < 0 Then
        abs1 = st
        AddField Info, base, (o + 8), 4, (p & " start"), NumText(st)
      ElseIf i = 1 Then
        abs1 = (LExtStart + st)
        AddField Info, base, (o + 8), 4, (p & " start"), (NumText(st) & " = sector " & NumText(abs1))
      Else
        abs1 = (Sector + st)
        AddField Info, base, (o + 8), 4, (p & " start"), (NumText(st) & " = sector " & NumText(abs1))
      End If
      If (t <> 0) And (abs1 < LReader.SectorCount) Then Info.Fields(Info.FieldCount - 1).JumpPos = (abs1 * LSectorSize)
      AddField Info, base, (o + 12), 4, (p & " sectors"), (NumText(n) & " (" & SizeText(n * LSectorSize) & ")")
    End If
  Next i
  AddField Info, base, &H1FE, 2, "Boot signature", (Hex2(b(510)) & " " & Hex2(b(511)))
  StructSetCheck Info, ((b(510) = &H55) And (b(511) = &HAA)), "should be 55 AA"
End Sub

Private Sub DescribeGptHeader(ByVal Copy As Long, Info As STRUCT_INFO)
  Dim b() As Byte, base As Currency, hs As Long
  With LGpt(Copy)
    base = (.HeaderLBA * LSectorSize)
    Info.Start = base
    Info.Length = LSectorSize
    Info.Where = ("Sector " & NumText(.HeaderLBA))
    If Copy = 0 Then Info.Title = "GPT header" Else Info.Title = "GPT backup header"
    If ReadSector(.HeaderLBA, b) = False Then
      Info.Title = (Info.Title & " (the sector could not be read)")
      Exit Sub
    End If
    AddField Info, base, 0, 8, "Signature", AsciiAt(b, 0, 8)
    StructSetCheck Info, (AsciiAt(b, 0, 8) = "EFI PART"), "should be EFI PART"
    AddField Info, base, 8, 4, "Revision", (CStr(b(10) + (b(11) * 256&)) & "." & CStr(b(8) + (b(9) * 256&)))
    hs = CLng(ULong(b, 12))
    AddField Info, base, 12, 4, "Header size", NumText(hs)
    AddField Info, base, 16, 4, "Header CRC32", Hex8(.HeaderCrcFound)
    If .HeaderCrcDone Then StructSetCheck Info, (.HeaderCrcFound = .HeaderCrcComputed), ("computed " & Hex8(.HeaderCrcComputed))
    AddField Info, base, 24, 8, "This header at", NumText(ULong64(b, 24))
    StructSetCheck Info, (ULong64(b, 24) = .HeaderLBA), ("read from " & NumText(.HeaderLBA))
    AddField Info, base, 32, 8, "Other header at", NumText(.BackupLBA)
    If .BackupLBA < LReader.SectorCount Then Info.Fields(Info.FieldCount - 1).JumpPos = (.BackupLBA * LSectorSize)
    AddField Info, base, 40, 8, "First usable", NumText(ULong64(b, 40))
    AddField Info, base, 48, 8, "Last usable", NumText(ULong64(b, 48))
    AddField Info, base, 56, 16, "Disk GUID", GuidText(b, 56)
    AddField Info, base, 72, 8, "Entries at", NumText(.EntriesLBA)
    If .EntriesLBA < LReader.SectorCount Then Info.Fields(Info.FieldCount - 1).JumpPos = (.EntriesLBA * LSectorSize)
    AddField Info, base, 80, 4, "Number of entries", NumText(.EntryCount)
    AddField Info, base, 84, 4, "Entry size", NumText(.EntrySize)
    AddField Info, base, 88, 4, "Entries CRC32", Hex8(.EntriesCrcFound)
    If .EntriesCrcDone Then StructSetCheck Info, (.EntriesCrcFound = .EntriesCrcComputed), ("computed " & Hex8(.EntriesCrcComputed))
  End With
End Sub

Private Sub DescribeGptEntry(ByVal Copy As Long, ByVal Index As Long, Info As STRUCT_INFO)
  Dim b() As Byte, p As Currency, sec As Currency, o As Long, cnt As Long, isEmpty As Boolean, k As Long
  Dim base As Currency, first As Currency, last As Currency, nm As String, ch As Long, tg As String
  With LGpt(Copy)
    p = ((.EntriesLBA * LSectorSize) + (CCur(Index) * .EntrySize))
    Info.Start = p
    Info.Length = .EntrySize
    Info.Title = ("GPT entry " & CStr(Index + 1) & " of " & CStr(.EntryCount))
    If Copy = 1 Then Info.Title = (Info.Title & " (backup)")
  End With
  sec = SectorOf(p)
  base = (sec * LSectorSize)
  o = CLng(p - base)
  Info.Where = ("Sector " & NumText(sec) & ", bytes " & Hex3(o) & "-" & Hex3(o + 127))
  cnt = 1
  If (o + 128) > LSectorSize Then cnt = 2
  If ReadSectorsOK(sec, cnt, b) = False Then
    Info.Title = (Info.Title & " (could not be read)")
    Exit Sub
  End If
  isEmpty = True
  For k = 0 To 15
    If b(o + k) <> 0 Then isEmpty = False
  Next k
  If isEmpty Then
    AddField Info, base, o, 128, "Unused entry", ""
    Exit Sub
  End If
  tg = GuidText(b, o)
  AddField Info, base, o, 16, "Type", GptTypeName(tg)
  AddField Info, base, o, 16, "Type GUID", tg
  AddField Info, base, (o + 16), 16, "Unique GUID", GuidText(b, (o + 16))
  first = ULong64(b, (o + 32))
  last = ULong64(b, (o + 40))
  AddField Info, base, (o + 32), 8, "First sector", NumText(first)
  If first < LReader.SectorCount Then Info.Fields(Info.FieldCount - 1).JumpPos = (first * LSectorSize)
  If last >= first Then
    AddField Info, base, (o + 40), 8, "Last sector", (NumText(last) & " (" & SizeText(((last - first) + 1) * LSectorSize) & ")")
  Else
    AddField Info, base, (o + 40), 8, "Last sector", NumText(last)
  End If
  AddField Info, base, (o + 48), 8, "Attributes", (HexBytesRev(b, (o + 48), 8) & AttributeText(b, (o + 48)))
  For k = 0 To 35
    ch = (b(o + 56 + (k * 2)) + (b(o + 57 + (k * 2)) * 256&))
    If ch = 0 Then Exit For
    nm = (nm & ChrW$(ch))
  Next k
  AddField Info, base, (o + 56), 72, "Name", nm
End Sub

Private Function AttributeText(b() As Byte, ByVal o As Long) As String
  Dim s As String
  If (b(o) And 1) <> 0 Then s = (s & ", required")
  If (b(o) And 2) <> 0 Then s = (s & ", no block I/O")
  If (b(o) And 4) <> 0 Then s = (s & ", BIOS bootable")
  If (b(o + 7) And &H10) <> 0 Then s = (s & ", read-only")
  If (b(o + 7) And &H40) <> 0 Then s = (s & ", hidden")
  If (b(o + 7) And &H80) <> 0 Then s = (s & ", no drive letter")
  If Len(s) > 0 Then AttributeText = (" (" & Mid$(s, 3) & ")")
End Function

Private Sub AddField(Info As STRUCT_INFO, ByVal SectorStart As Currency, ByVal Offset As Long, ByVal Length As Long, ByVal Name As String, ByVal Value As String)
  StructAddAt Info, (SectorStart + Offset), Length, Name, Value, LSectorSize
End Sub

'A field at a byte of the source; its offset is shown within its sector of SectorSize bytes. (Also for
'modFat.)
Public Sub StructAddAt(Info As STRUCT_INFO, ByVal Pos As Currency, ByVal Length As Long, ByVal Name As String, ByVal Value As String, ByVal SectorSize As Long)
  Dim q As Currency
  q = Int(CDbl(Pos) / CDbl(SectorSize))
  If (q * SectorSize) > Pos Then q = (q - 1)
  If ((q + 1) * SectorSize) <= Pos Then q = (q + 1)
  With Info
    If .FieldCount > UBound(.Fields) Then ReDim Preserve .Fields(0 To ((.FieldCount * 2) + 7))
    With .Fields(.FieldCount)
      .Pos = Pos
      .Length = Length
      .Offset = CLng(Pos - (q * SectorSize))
      .Name = Name
      .Value = Value
      .Check = CHECK_NONE
      .CheckText = ""
      .JumpPos = -1
    End With
    .FieldCount = (.FieldCount + 1)
  End With
End Sub

'The check of the last field added: "OK", or Wrong as what is wrong. (Also for modFat.)
Public Sub StructSetCheck(Info As STRUCT_INFO, ByVal IsOK As Boolean, ByVal Wrong As String)
  With Info.Fields(Info.FieldCount - 1)
    If IsOK Then
      .Check = CHECK_OK
      .CheckText = "OK"
    Else
      .Check = CHECK_FAILED
      .CheckText = Wrong
    End If
  End With
End Sub

'--- Names ---

Public Function MbrTypeName(ByVal T As Long) As String
  Select Case T
    Case &H0: MbrTypeName = "empty"
    Case &H1: MbrTypeName = "FAT12"
    Case &H4: MbrTypeName = "FAT16 (< 32 MB)"
    Case &H5: MbrTypeName = "extended"
    Case &H6: MbrTypeName = "FAT16"
    Case &H7: MbrTypeName = "NTFS / exFAT"
    Case &HB: MbrTypeName = "FAT32"
    Case &HC: MbrTypeName = "FAT32 (LBA)"
    Case &HE: MbrTypeName = "FAT16 (LBA)"
    Case &HF: MbrTypeName = "extended (LBA)"
    Case &H11, &H14, &H16, &H17, &H1B, &H1C, &H1E: MbrTypeName = "hidden FAT/NTFS"
    Case &H27: MbrTypeName = "Windows recovery"
    Case &H42: MbrTypeName = "dynamic disk"
    Case &H82: MbrTypeName = "Linux swap"
    Case &H83: MbrTypeName = "Linux"
    Case &H85: MbrTypeName = "Linux extended"
    Case &H8E: MbrTypeName = "Linux LVM"
    Case &HA5: MbrTypeName = "FreeBSD"
    Case &HAF: MbrTypeName = "Apple HFS"
    Case &HEE: MbrTypeName = "GPT protective"
    Case &HEF: MbrTypeName = "EFI system"
    Case &HFD: MbrTypeName = "Linux RAID"
    Case Else: MbrTypeName = "unknown"
  End Select
End Function

Public Function GptTypeName(ByVal Guid As String) As String
  Select Case Guid
    Case "C12A7328-F81F-11D2-BA4B-00A0C93EC93B": GptTypeName = "EFI system"
    Case "E3C9E316-0B5C-4DB8-817D-F92DF00215AE": GptTypeName = "Microsoft reserved"
    Case "EBD0A0A2-B9E5-4433-87C0-68B6B72699C7": GptTypeName = "Basic data"
    Case "DE94BBA4-06D1-4D40-A16A-BFD50179D6AC": GptTypeName = "Windows recovery"
    Case "5808C8AA-7E8F-42E0-85D2-E1E90434CFB3": GptTypeName = "LDM metadata"
    Case "AF9B60A0-1431-4F62-BC68-3311714A69AD": GptTypeName = "LDM data"
    Case "E75CAF8F-F680-4CEE-AFA3-B001E56EFC2D": GptTypeName = "Storage Spaces"
    Case "0FC63DAF-8483-4772-8E79-3D69D8477DE4": GptTypeName = "Linux file system"
    Case "0657FD6D-A4AB-43C4-84E5-0933C84B4F4F": GptTypeName = "Linux swap"
    Case "E6D6D379-F507-44C2-A23C-238F2A3DF928": GptTypeName = "Linux LVM"
    Case "21686148-6449-6E6F-744E-656564454649": GptTypeName = "BIOS boot"
    Case "48465300-0000-11AA-AA11-00306543ECAC": GptTypeName = "Apple HFS+"
    Case "7C3457EF-0000-11AA-AA11-00306543ECAC": GptTypeName = "Apple APFS"
    Case Else: GptTypeName = "unknown type"
  End Select
End Function

'--- Bytes ---

Private Function ReadSector(ByVal Sector As Currency, b() As Byte) As Boolean
  ReadSector = ReadSectorsOK(Sector, 1, b)
End Function

'True when every sector was read.
Private Function ReadSectorsOK(ByVal Sector As Currency, ByVal Count As Long, b() As Byte) As Boolean
  Dim e() As Long, i As Long
  If LReader Is Nothing Then Exit Function
  If LReader.ReadSectors(Sector, Count, b, e) <> Count Then Exit Function
  For i = 0 To (Count - 1)
    If e(i) <> 0 Then Exit Function
  Next i
  ReadSectorsOK = True
End Function

Private Function SectorOf(ByVal Pos As Currency) As Currency
  Dim q As Currency
  q = Int(CDbl(Pos) / CDbl(LSectorSize))
  If (q * LSectorSize) > Pos Then q = (q - 1)
  If ((q + 1) * LSectorSize) <= Pos Then q = (q + 1)
  SectorOf = q
End Function

'An unsigned 32-bit number (little-endian).
Private Function ULong(b() As Byte, ByVal o As Long) As Currency
  ULong = (((CCur(b(o)) + (CCur(b(o + 1)) * 256)) + (CCur(b(o + 2)) * 65536)) + (CCur(b(o + 3)) * 16777216))
End Function

'An unsigned 64-bit number; Currency holds up to 2^63 / 10 000, so a larger one becomes that maximum.
Private Function ULong64(b() As Byte, ByVal o As Long) As Currency
  Dim hi As Currency
  hi = ULong(b, (o + 4))
  If hi > 214747 Then
    ULong64 = 922337203685477@
  Else
    ULong64 = (ULong(b, o) + (hi * 4294967296@))
  End If
End Function

'A signed 32-bit number, as a CRC32 is kept.
Private Function SLong(b() As Byte, ByVal o As Long) As Long
  Dim v As Long
  v = ((b(o) Or (b(o + 1) * 256&)) Or (b(o + 2) * 65536))
  v = (v Or ((b(o + 3) And &H7F) * 16777216))
  If (b(o + 3) And &H80) <> 0 Then v = (v Or &H80000000)
  SLong = v
End Function

Private Function AsciiAt(b() As Byte, ByVal o As Long, ByVal n As Long) As String
  Dim i As Long, s As String
  For i = 0 To (n - 1)
    If (b(o + i) >= 32) And (b(o + i) < 127) Then s = (s & Chr$(b(o + i))) Else s = (s & ".")
  Next i
  AsciiAt = s
End Function

Private Function Hex2(ByVal v As Long) As String
  Hex2 = Right$(("0" & Hex$(v)), 2)
End Function

Private Function Hex3(ByVal v As Long) As String
  Hex3 = Right$(("00" & Hex$(v)), 3)
End Function

Public Function Hex8(ByVal v As Long) As String
  Hex8 = Right$(("0000000" & Hex$(v)), 8)
End Function

'n bytes as one hex number (little-endian: the last byte first).
Private Function HexBytesRev(b() As Byte, ByVal o As Long, ByVal n As Long) As String
  Dim i As Long, s As String
  For i = (n - 1) To 0 Step -1
    s = (s & Hex2(b(o + i)))
  Next i
  HexBytesRev = s
End Function

'A GUID as Windows writes it: the first three parts little-endian.
Private Function GuidText(b() As Byte, ByVal o As Long) As String
  Dim s As String, i As Long
  s = (HexBytesRev(b, o, 4) & "-" & HexBytesRev(b, (o + 4), 2) & "-" & HexBytesRev(b, (o + 6), 2) & "-")
  s = (s & Hex2(b(o + 8)) & Hex2(b(o + 9)) & "-")
  For i = 10 To 15
    s = (s & Hex2(b(o + i)))
  Next i
  GuidText = s
End Function

'--- CRC32 (the one the GPT uses: polynomial EDB88320) ---

Public Function Crc32(Data() As Byte, ByVal Start As Long, ByVal Length As Long) As Long
  Dim i As Long, c As Long
  If CrcReady = False Then MakeCrcTable
  c = &HFFFFFFFF
  For i = Start To ((Start + Length) - 1)
    c = ((((c And &HFFFFFF00) \ &H100) And &HFFFFFF) Xor CrcTable((c Xor Data(i)) And &HFF))
  Next i
  Crc32 = (Not c)
End Function

Private Sub MakeCrcTable()
  Dim i As Long, k As Long, c As Long
  For i = 0 To 255
    c = i
    For k = 1 To 8
      If (c And 1) <> 0 Then
        c = ((((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF) Xor &HEDB88320)
      Else
        c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF)
      End If
    Next k
    CrcTable(i) = c
  Next i
  CrcReady = True
End Sub
