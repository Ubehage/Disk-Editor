Attribute VB_Name = "modExFat"
Option Explicit

'exFAT (WORKPLAN T1.6): finds the exFAT volumes of a source (modStruct.LoadLayout asks for each partition
'start, and for sector 0 of a volume or an image) and describes, for the Structure panel and tools/readtest,
'the main and backup boot regions (their checksum sectors checked), the FAT, the allocation bitmap, the
'up-case table (its checksum checked), directory entry sets (file, stream extension and name entries, with
'the set checksum and the name hash checked) and data clusters. A file's clusters are followed through the
'FAT, or as one run when its stream extension says "no FAT chain". Cluster numbers are Longs: a volume of
'more than 2 147 483 640 clusters is not decoded. Only reads.

Public Type EX_VOLUME
  Start As Currency        'its first byte in the source
  StartSector As Currency  'its first sector in the source
  OnDisk As Boolean        'it lies on a disk (or a disk image): its sectors are also named as disk sectors
  EbrSector As Currency    'in a logical partition: the sector of its EBR (0 = not in one)
  Bps As Long              'bytes per sector, from the boot sector
  SecPerClus As Long
  ClusterBytes As Long
  FatOffset As Long        'volume sectors
  FatLength As Long
  NumFats As Long
  ActiveFat As Long        '0 or 1: the FAT and bitmap in use (volume flags bit 0)
  HeapOffset As Long       'the volume sector of cluster 2
  ClusterCount As Long     'clusters 2 .. ClusterCount + 1
  RootCluster As Long
  TotalSectors As Currency 'the volume length
  Serial As Long
  Label As String          'from the root folder's volume label entry
  BitmapCluster As Long    '0 = no allocation bitmap entry found
  BitmapBytes As Currency
  BitmapNoFat As Boolean   'its clusters are consecutive and have no FAT chain
  UpcaseCluster As Long
  UpcaseBytes As Currency
  UpcaseNoFat As Boolean
  UpcaseSum As Long        'the checksum the up-case table entry holds
  UpcaseSumComputed As Long
  UpcaseLoaded As Boolean  'Up() holds the table
  Up() As Integer          'character -> its upper case (as a signed 16-bit number)
End Type

'A file or folder ExWalk found (for the test program).
Public Type EX_ENTRY
  Path As String           'the folder holding it, "\" = the root
  Name As String
  Attr As Long
  Size As Currency         'the data length
  ValidSize As Currency
  FirstCluster As Long
  NoFatChain As Boolean
  Modified As String       '"2026-12-17 14:03:22.45", as stored (local time)
  Created As String
  SetOK As Boolean         'the set checksum is right
  HashOK As Boolean        'the name hash is right (True when the up-case table could not be read)
  Pos As Currency          'its file entry's first byte
End Type

'A folder: where its entries are.
Private Type EX_DIR
  Path As String
  First As Long
  NoFat As Boolean
  Bytes As Currency        'its length (the root: the length of its chain)
End Type

Private Type BYTE_CACHE
  Start As Currency        '-1 = empty
  Length As Long
  Data() As Byte
End Type

Public ExVols() As EX_VOLUME
Public ExVolCount As Long
Public ExEntries() As EX_ENTRY
Public ExEntryCount As Long

Private Const ATTR_READONLY As Long = &H1
Private Const ATTR_HIDDEN As Long = &H2
Private Const ATTR_SYSTEM As Long = &H4
Private Const ATTR_DIRECTORY As Long = &H10
Private Const ATTR_ARCHIVE As Long = &H20
Private Const CACHE_BYTES As Long = 65536
Private Const MAX_DIRS As Long = 20000          'the directory map gives up past this many folders
Private Const MAX_ENTRIES As Long = 200000
Private Const MAX_DIR_BYTES As Long = 33554432  'a larger folder (exFAT allows 256 MB) is walked this far
Private Const MAX_UPCASE_BYTES As Long = 262144
Private Const MAX_RUNS As Long = 256            'runs of the allocation bitmap listed for one sector

Private Declare Sub EX_CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private XReader As DiskReader
Private XCache(0 To 1) As BYTE_CACHE   '0: the FAT, 1: the allocation bitmap
Private DirMap As Collection           'key "v:c" -> path, first cluster, no FAT chain, bytes, the cluster's index
Private DirMapDone() As Boolean
Private DirMapFull() As Boolean        'every folder was walked

'--- Finding the volumes ---

Public Sub ExClear(Reader As DiskReader)
  Set XReader = Reader
  ExVolCount = 0
  ReDim ExVols(0 To 0)
  ExEntryCount = 0
  ReDim ExEntries(0 To 0)
  XCache(0).Start = -1
  XCache(1).Start = -1
  Set DirMap = New Collection
  ReDim DirMapDone(0 To 0)
  ReDim DirMapFull(0 To 0)
End Sub

'True when the sector bytes are an exFAT boot sector.
Public Function IsExFatBoot(b() As Byte) As Boolean
  If UBound(b) < 511 Then Exit Function
  If (b(0) <> &HEB) Or (b(1) <> &H76) Or (b(2) <> &H90) Then Exit Function
  If AsciiText(b, 3, 8) <> "EXFAT   " Then Exit Function
  If (b(510) <> &H55) Or (b(511) <> &HAA) Then Exit Function
  If (b(108) < 9) Or (b(108) > 12) Then Exit Function
  If (CLng(b(108)) + b(109)) > 25 Then Exit Function
  If (b(110) <> 1) And (b(110) <> 2) Then Exit Function
  IsExFatBoot = True
End Function

'Adds the volume at a sector of the source when its first sector is an exFAT boot sector. EbrSector: the
'EBR of the logical partition it is in (0 = none).
Public Function ExTryAdd(ByVal Sector As Currency, ByVal OnDisk As Boolean, Optional ByVal EbrSector As Currency = 0) As Boolean
  Dim b() As Byte, v As EX_VOLUME, i As Long
  If XReader Is Nothing Then Exit Function
  If ReadBytes((Sector * XReader.SectorSize), 512, b) = False Then Exit Function
  If IsExFatBoot(b) = False Then Exit Function
  For i = 0 To (ExVolCount - 1)
    If ExVols(i).StartSector = Sector Then Exit Function
  Next i
  'Every number kept as a Long must fit one.
  If (U32(b, 80) > 2147483647@) Or (U32(b, 84) > 2147483647@) Or (U32(b, 88) > 2147483647@) Then Exit Function
  If (U32(b, 92) < 1) Or (U32(b, 92) > 2147483640@) Or (U32(b, 96) > 2147483647@) Then Exit Function
  With v
    .StartSector = Sector
    .Start = (Sector * XReader.SectorSize)
    .OnDisk = OnDisk
    .EbrSector = EbrSector
    .Bps = Pow2(b(108))
    .SecPerClus = Pow2(b(109))
    .ClusterBytes = (.Bps * .SecPerClus)
    .TotalSectors = U64(b, 72)
    If .TotalSectors > Int(900000000000000@ / .Bps) Then .TotalSectors = Int(900000000000000@ / .Bps)
    .FatOffset = CLng(U32(b, 80))
    .FatLength = CLng(U32(b, 84))
    .HeapOffset = CLng(U32(b, 88))
    .ClusterCount = CLng(U32(b, 92))
    .RootCluster = CLng(U32(b, 96))
    .Serial = SLong32(b, 100)
    .NumFats = b(110)
    .ActiveFat = (b(106) And 1)
    If .ActiveFat >= .NumFats Then .ActiveFat = 0
    ReDim .Up(0 To 0)
  End With
  If ExVolCount > UBound(ExVols) Then ReDim Preserve ExVols(0 To ((ExVolCount * 2) + 3))
  ExVols(ExVolCount) = v
  ExVolCount = (ExVolCount + 1)
  ReDim Preserve DirMapDone(0 To ExVolCount)
  ReDim Preserve DirMapFull(0 To ExVolCount)
  LoadMeta (ExVolCount - 1)
  ExTryAdd = True
End Function

'The root folder's allocation bitmap, up-case table and volume label entries, then the up-case table.
Private Sub LoadMeta(ByVal v As Long)
  Dim b() As Byte, ep() As Currency, n As Long, k As Long, o As Long, j As Long, s As String
  With ExVols(v)
    If (.RootCluster < 2) Or (.RootCluster > (.ClusterCount + 1)) Then Exit Sub
    n = ReadRun(v, .RootCluster, False, 0, 65536, b, ep)
    For k = 0 To ((n \ 32) - 1)
      o = (k * 32)
      If b(o) = 0 Then Exit For
      Select Case b(o)
        Case &H81
          'With two FATs there are two bitmaps: the one whose flag names the active FAT.
          If (.BitmapCluster = 0) Or ((b(o + 1) And 1) = .ActiveFat) Then
            .BitmapCluster = ClusterOf(b, (o + 20))
            .BitmapBytes = U64(b, (o + 24))
          End If
        Case &H82
          .UpcaseSum = SLong32(b, (o + 4))
          .UpcaseCluster = ClusterOf(b, (o + 20))
          .UpcaseBytes = U64(b, (o + 24))
        Case &H83
          s = ""
          For j = 0 To (b(o + 1) - 1)
            If j > 10 Then Exit For
            s = (s & ChrW$(U16(b, ((o + 2) + (j * 2)))))
          Next j
          .Label = s
      End Select
    Next k
  End With
  ExVols(v).BitmapNoFat = HasNoChain(v, ExVols(v).BitmapCluster, ExVols(v).BitmapBytes)
  ExVols(v).UpcaseNoFat = HasNoChain(v, ExVols(v).UpcaseCluster, ExVols(v).UpcaseBytes)
  LoadUpcase v
End Sub

'True when a run of more than one cluster has no FAT chain: its first cluster's FAT entry is 0. (The
'bitmap and up-case table entries have no "no FAT chain" flag.)
Private Function HasNoChain(ByVal v As Long, ByVal First As Long, ByVal Bytes As Currency) As Boolean
  If (First < 2) Or (First > (ExVols(v).ClusterCount + 1)) Then Exit Function
  If ClustersFor(v, Bytes) <= 1 Then Exit Function
  HasNoChain = (ExFatValue(v, ExVols(v).ActiveFat, First) = 0)
End Function

'Reads and decodes the up-case table: a list of the upper case of each character from 0 on, where FFFF and
'a count stand for that many characters that stay as they are.
Private Sub LoadUpcase(ByVal v As Long)
  Dim b() As Byte, ep() As Currency, n As Long, i As Long, ch As Long, w As Long, tbl() As Integer
  With ExVols(v)
    .UpcaseLoaded = False
    If (.UpcaseCluster < 2) Or (.UpcaseBytes < 2) Or (.UpcaseBytes > MAX_UPCASE_BYTES) Then Exit Sub
    n = CLng(.UpcaseBytes)
    If ReadRun(v, .UpcaseCluster, .UpcaseNoFat, 0, (((n + 31) \ 32) * 32), b, ep) < n Then Exit Sub
    .UpcaseSumComputed = Sum32(b, n, False)
  End With
  ReDim tbl(0 To 65535)
  For i = 0 To 65535
    tbl(i) = IntOf(i)
  Next i
  i = 0
  ch = 0
  Do While ((i + 1) < n) And (ch <= 65535)
    w = U16(b, i)
    If (w = &HFFFF&) And ((i + 3) < n) Then
      ch = (ch + U16(b, (i + 2)))
      i = (i + 4)
    Else
      tbl(ch) = IntOf(w)
      ch = (ch + 1)
      i = (i + 2)
    End If
  Loop
  ExVols(v).Up = tbl
  ExVols(v).UpcaseLoaded = True
End Sub

'--- Positions and chains ---

'The exFAT volume holding a byte, -1 = none.
Public Function ExVolumeAt(ByVal Pos As Currency) As Long
  Dim i As Long
  ExVolumeAt = -1
  For i = 0 To (ExVolCount - 1)
    With ExVols(i)
      If (Pos >= .Start) And (Pos < (.Start + (.TotalSectors * .Bps))) Then
        ExVolumeAt = i
        Exit Function
      End If
    End With
  Next i
End Function

'The cluster holding a byte of volume v, -1 outside its cluster heap.
Public Function ExClusterAt(ByVal v As Long, ByVal Pos As Currency) As Long
  Dim rel As Currency
  ExClusterAt = -1
  With ExVols(v)
    rel = (DivFloor((Pos - .Start), .Bps) - .HeapOffset)
    If rel < 0 Then Exit Function
    rel = DivFloor(rel, .SecPerClus)
    If rel >= .ClusterCount Then Exit Function
    ExClusterAt = (CLng(rel) + 2)
  End With
End Function

'The first byte of a cluster.
Public Function ExClusterPos(ByVal v As Long, ByVal Cluster As Long) As Currency
  With ExVols(v)
    ExClusterPos = (.Start + ((CCur(.HeapOffset) + (CCur(Cluster - 2) * .SecPerClus)) * .Bps))
  End With
End Function

'The first byte of a cluster's entry in FAT copy Copy (0 = the first FAT).
Public Function ExEntryPos(ByVal v As Long, ByVal Copy As Long, ByVal Cluster As Long) As Currency
  With ExVols(v)
    ExEntryPos = ((.Start + ((CCur(.FatOffset) + (CCur(Copy) * .FatLength)) * .Bps)) + (CCur(Cluster) * 4))
  End With
End Function

'The value of a cluster's FAT entry (0 to FFFFFFFF); -1 when it cannot be read.
Public Function ExFatValue(ByVal v As Long, ByVal Copy As Long, ByVal Cluster As Long) As Currency
  Dim b() As Byte
  ExFatValue = -1
  If CachedBytes(0, ExEntryPos(v, Copy, Cluster), 4, b) Then ExFatValue = U32(b, 0)
End Function

'The next cluster of a chain (in the active FAT), or -1 at its end (end mark, 0, bad, out of range).
Public Function ExNext(ByVal v As Long, ByVal Cluster As Long) As Long
  Dim x As Currency
  ExNext = -1
  x = ExFatValue(v, ExVols(v).ActiveFat, Cluster)
  If (x >= 2) And (x <= (ExVols(v).ClusterCount + 1)) Then ExNext = CLng(x)
End Function

'What a FAT entry's value means.
Public Function ExValueText(ByVal v As Long, ByVal x As Currency) As String
  If x < 0 Then
    ExValueText = "(could not be read)"
  ElseIf x = 0 Then
    ExValueText = "0 (no chain: free, or a contiguous file's)"
  ElseIf x = 4294967295@ Then
    ExValueText = "end of chain"
  ElseIf x = 4294967287@ Then
    ExValueText = "bad cluster"
  ElseIf x >= 4294967288@ Then
    ExValueText = ("reserved (" & HexText(x) & ")")
  ElseIf (x >= 2) And (x <= (ExVols(v).ClusterCount + 1)) Then
    ExValueText = ("next " & NumText(x))
  Else
    ExValueText = ("invalid " & NumText(x))
  End If
End Function

'The number of clusters Bytes take (at least 0).
Private Function ClustersFor(ByVal v As Long, ByVal Bytes As Currency) As Currency
  If Bytes <= 0 Then Exit Function
  ClustersFor = DivFloor((Bytes + (ExVols(v).ClusterBytes - 1)), ExVols(v).ClusterBytes)
End Function

'The clusters of a file or folder as ranges ("5-7,12,20-21"), at most MaxRanges of them ("..." after):
'one range when NoFat, else its FAT chain. "" without a first cluster.
Public Function ExChainText(ByVal v As Long, ByVal First As Long, ByVal NoFat As Boolean, ByVal Bytes As Currency, ByVal MaxRanges As Long) As String
  Dim c As Long, a As Long, prev As Long, n As Long, s As String, steps As Long, nx As Long, cnt As Currency, last As Long
  last = (ExVols(v).ClusterCount + 1)
  If (First < 2) Or (First > last) Then Exit Function
  If NoFat Then
    cnt = ClustersFor(v, Bytes)
    If cnt < 1 Then cnt = 1
    If ((CCur(First) + cnt) - 1) > last Then cnt = ((CCur(last) - First) + 1)
    If cnt = 1 Then ExChainText = CStr(First) Else ExChainText = (CStr(First) & "-" & CStr((CCur(First) + cnt) - 1))
    Exit Function
  End If
  c = First
  a = c
  prev = c
  Do
    steps = (steps + 1)
    nx = ExNext(v, c)
    If (nx = (prev + 1)) And (steps <= ExVols(v).ClusterCount) Then
      prev = nx
      c = nx
    Else
      If a = prev Then s = (s & "," & CStr(a)) Else s = (s & "," & CStr(a) & "-" & CStr(prev))
      n = (n + 1)
      If (nx < 0) Or (steps > ExVols(v).ClusterCount) Then Exit Do
      If n >= MaxRanges Then
        s = (s & ",...")
        Exit Do
      End If
      a = nx
      prev = nx
      c = nx
    End If
  Loop
  ExChainText = Mid$(s, 2)
End Function

'A cluster's bit in the allocation bitmap: 1 in use, 0 free, -1 not known.
Public Function ExBitmapBit(ByVal v As Long, ByVal Cluster As Long) As Long
  Dim p As Currency, b() As Byte
  ExBitmapBit = -1
  p = BitmapBytePos(v, Cluster)
  If p < 0 Then Exit Function
  If CachedBytes(1, p, 1, b) = False Then Exit Function
  If (b(0) And Pow2((Cluster - 2) Mod 8)) <> 0 Then ExBitmapBit = 1 Else ExBitmapBit = 0
End Function

'The byte of the allocation bitmap that holds a cluster's bit, -1 = none.
Private Function BitmapBytePos(ByVal v As Long, ByVal Cluster As Long) As Currency
  BitmapBytePos = -1
  With ExVols(v)
    If (.BitmapCluster < 2) Or (Cluster < 2) Or (Cluster > (.ClusterCount + 1)) Then Exit Function
    If CCur((Cluster - 2) \ 8) >= .BitmapBytes Then Exit Function
    BitmapBytePos = RunPos(v, .BitmapCluster, .BitmapNoFat, CCur((Cluster - 2) \ 8))
  End With
End Function

'How many clusters of a file or folder the allocation bitmap does not mark as in use (for the test program).
Public Function ExRunNotInUse(ByVal v As Long, ByVal First As Long, ByVal NoFat As Boolean, ByVal Bytes As Currency) As Long
  Dim n As Currency, i As Currency, c As Long, cnt As Long
  If (First < 2) Or (First > (ExVols(v).ClusterCount + 1)) Then Exit Function
  n = ClustersFor(v, Bytes)
  c = First
  Do While (i < n) And (c >= 2)
    If ExBitmapBit(v, c) <> 1 Then cnt = (cnt + 1)
    i = (i + 1)
    If NoFat Then
      c = (c + 1)
      If c > (ExVols(v).ClusterCount + 1) Then Exit Do
    Else
      c = ExNext(v, c)
    End If
  Loop
  ExRunNotInUse = cnt
End Function

'The source position of a byte of a file or folder, -1 past its chain.
Private Function RunPos(ByVal v As Long, ByVal First As Long, ByVal NoFat As Boolean, ByVal Offset As Currency) As Currency
  Dim ci As Currency, i As Currency, c As Long, cb As Long
  RunPos = -1
  cb = ExVols(v).ClusterBytes
  ci = DivFloor(Offset, cb)
  If NoFat Then
    If (CCur(First) + ci) > (ExVols(v).ClusterCount + 1) Then Exit Function
    c = CLng(First + ci)
  Else
    c = First
    For i = 1 To ci
      c = ExNext(v, c)
      If c < 0 Then Exit Function
    Next i
  End If
  RunPos = (ExClusterPos(v, c) + (Offset - (ci * cb)))
End Function

'The index of a cluster in a file or folder (False when it is not one of its clusters).
Private Function InRun(ByVal v As Long, ByVal First As Long, ByVal NoFat As Boolean, ByVal Bytes As Currency, ByVal Cluster As Long, Index As Long) As Boolean
  Dim n As Currency, i As Long, c As Long
  If First < 2 Then Exit Function
  n = ClustersFor(v, Bytes)
  If NoFat Then
    If (Cluster >= First) And (CCur(Cluster - First) < n) Then
      Index = (Cluster - First)
      InRun = True
    End If
    Exit Function
  End If
  c = First
  Do While (c >= 2) And (CCur(i) < n)
    If c = Cluster Then
      Index = i
      InRun = True
      Exit Function
    End If
    i = (i + 1)
    c = ExNext(v, c)
  Loop
End Function

'The clusters of a FAT chain.
Private Function ChainLength(ByVal v As Long, ByVal First As Long) As Long
  Dim c As Long, n As Long
  c = First
  Do While (c >= 2) And (n <= ExVols(v).ClusterCount)
    n = (n + 1)
    c = ExNext(v, c)
  Loop
  ChainLength = n
End Function

'n bytes of a file or folder from its byte Offset (a multiple of 32): through the FAT, or (NoFat) from
'consecutive clusters. ep(i): the source position of the i-th 32 bytes read. Returns how many bytes were
'read: fewer at the end of the chain or at a sector that could not be read.
Private Function ReadRun(ByVal v As Long, ByVal First As Long, ByVal NoFat As Boolean, ByVal Offset As Currency, ByVal n As Long, b() As Byte, ep() As Currency) As Long
  Dim cb As Long, ci As Currency, c As Long, i As Currency, inOff As Long, piece As Long, got As Long, part() As Byte, k As Long, last As Long
  If n <= 0 Then Exit Function
  ReDim b(0 To (n - 1))
  ReDim ep(0 To ((n \ 32) + 1))
  cb = ExVols(v).ClusterBytes
  last = (ExVols(v).ClusterCount + 1)
  ci = DivFloor(Offset, cb)
  inOff = CLng(Offset - (ci * cb))
  If NoFat Then
    If (CCur(First) + ci) > last Then Exit Function
    c = CLng(First + ci)
  Else
    c = First
    For i = 1 To ci
      c = ExNext(v, c)
      If c < 0 Then Exit Function
    Next i
  End If
  Do While got < n
    If (c < 2) Or (c > last) Then Exit Do
    piece = (cb - inOff)
    If piece > (n - got) Then piece = (n - got)
    If ReadBytes((ExClusterPos(v, c) + inOff), piece, part) = False Then Exit Do
    EX_CopyMemory b(got), part(0), piece
    For k = 0 To ((piece \ 32) - 1)
      ep((got \ 32) + k) = ((ExClusterPos(v, c) + inOff) + (CCur(k) * 32))
    Next k
    got = (got + piece)
    inOff = 0
    If NoFat Then
      If c >= last Then Exit Do
      c = (c + 1)
    Else
      c = ExNext(v, c)
    End If
  Loop
  ReadRun = got
End Function

'--- Walking the folders ---

'Every file and folder of a volume into ExEntries (at most MAX_ENTRIES), and the folders' clusters into the
'directory map. False when the walk stopped early.
Public Function ExWalk(ByVal v As Long) As Boolean
  Dim q() As EX_DIR, qn As Long, qi As Long, ok As Boolean, d As EX_DIR
  ExEntryCount = 0
  ReDim ExEntries(0 To 63)
  ReDim q(0 To 63)
  ok = True
  q(0).Path = "\"
  q(0).First = ExVols(v).RootCluster
  q(0).NoFat = False
  q(0).Bytes = (CCur(ChainLength(v, ExVols(v).RootCluster)) * ExVols(v).ClusterBytes)
  qn = 1
  Do While qi < qn
    If (qi >= MAX_DIRS) Or (ExEntryCount >= MAX_ENTRIES) Then
      ok = False
      Exit Do
    End If
    d = q(qi)
    If WalkDir(v, d, q, qn) = False Then ok = False
    qi = (qi + 1)
  Loop
  DirMapDone(v) = True
  DirMapFull(v) = ok
  ExWalk = ok
End Function

'One folder: its clusters into the map, its entry sets into ExEntries, its subfolders onto the queue.
'False when it could not be read to its end.
Private Function WalkDir(ByVal v As Long, d As EX_DIR, q() As EX_DIR, qn As Long) As Boolean
  Dim b() As Byte, ep() As Currency, c As Long, i As Long, n As Currency, got As Long, want As Long, k As Long
  Dim cnt As Long, sc As Long, e As EX_ENTRY
  If (d.First < 2) Or (d.First > (ExVols(v).ClusterCount + 1)) Then
    WalkDir = True
    Exit Function
  End If
  n = ClustersFor(v, d.Bytes)
  c = d.First
  Do While (c >= 2) And (CCur(i) < n)
    On Error Resume Next
    DirMap.Add (d.Path & vbTab & CStr(d.First) & vbTab & CStr(CLng(d.NoFat)) & vbTab & CStr(d.Bytes) & vbTab & CStr(i)), (CStr(v) & ":" & CStr(c))
    On Error GoTo 0
    i = (i + 1)
    If d.NoFat Then
      If c >= (ExVols(v).ClusterCount + 1) Then Exit Do
      c = (c + 1)
    Else
      c = ExNext(v, c)
    End If
  Loop
  If d.Bytes > MAX_DIR_BYTES Then want = MAX_DIR_BYTES Else want = CLng(d.Bytes)
  want = ((want \ 32) * 32)
  got = ReadRun(v, d.First, d.NoFat, 0, want, b, ep)
  WalkDir = ((got = want) And (d.Bytes <= MAX_DIR_BYTES))
  cnt = (got \ 32)
  Do While k < cnt
    If b(k * 32) = 0 Then Exit Do
    If b(k * 32) = &H85 Then
      sc = b((k * 32) + 1)
      If (sc >= 2) And ((k + sc) < cnt) Then
        If ParseSet(v, b, k, sc, ep, d.Path, e) Then
          If ExEntryCount > UBound(ExEntries) Then ReDim Preserve ExEntries(0 To ((ExEntryCount * 2) + 63))
          ExEntries(ExEntryCount) = e
          ExEntryCount = (ExEntryCount + 1)
          If ((e.Attr And ATTR_DIRECTORY) <> 0) And (e.FirstCluster >= 2) Then
            If qn > UBound(q) Then ReDim Preserve q(0 To ((qn * 2) + 63))
            If d.Path = "\" Then q(qn).Path = ("\" & e.Name) Else q(qn).Path = (d.Path & "\" & e.Name)
            q(qn).First = e.FirstCluster
            q(qn).NoFat = e.NoFatChain
            q(qn).Bytes = e.Size
            qn = (qn + 1)
          End If
        End If
        k = ((k + sc) + 1)
      Else
        k = (k + 1)
      End If
    Else
      k = (k + 1)
    End If
  Loop
End Function

'The file entry set at entry k (SecondaryCount sc) of a folder's bytes. False without a stream extension.
Private Function ParseSet(ByVal v As Long, b() As Byte, ByVal k As Long, ByVal sc As Long, ep() As Currency, ByVal Path As String, e As EX_ENTRY) As Boolean
  Dim o As Long, j As Long, nm As String, nl As Long
  o = (k * 32)
  If b(o + 32) <> &HC0 Then Exit Function
  e.Path = Path
  e.Attr = U16(b, (o + 4))
  e.Created = TimeText(U32(b, (o + 8)), b(o + 20), b(o + 22), False)
  e.Modified = TimeText(U32(b, (o + 12)), b(o + 21), b(o + 23), False)
  e.NoFatChain = ((b(o + 33) And 2) <> 0)
  nl = b(o + 35)
  e.ValidSize = U64(b, (o + 40))
  e.FirstCluster = ClusterOf(b, (o + 52))
  e.Size = U64(b, (o + 56))
  For j = 2 To sc
    If b(o + (j * 32)) <> &HC1 Then Exit For
    nm = (nm & NamePart(b, (o + (j * 32)), True))
  Next j
  e.Name = Left$(nm, nl)
  e.SetOK = (SetChecksum(b, o, (sc + 1)) = U16(b, (o + 2)))
  e.HashOK = True
  If ExVols(v).UpcaseLoaded Then e.HashOK = (NameHash(v, e.Name) = U16(b, (o + 36)))
  e.Pos = ep(k)
  ParseSet = True
End Function

'The folder a cluster belongs to, and the cluster's index in it. False when it is not a folder's.
Private Function DirOf(ByVal v As Long, ByVal Cluster As Long, d As EX_DIR, Index As Long) As Boolean
  Dim s As String, p() As String
  If DirMapDone(v) = False Then Call ExWalk(v)
  On Error Resume Next
  s = DirMap((CStr(v) & ":" & CStr(Cluster)))
  On Error GoTo 0
  If Len(s) = 0 Then Exit Function
  p = Split(s, vbTab)
  d.Path = p(0)
  d.First = CLng(p(1))
  d.NoFat = (CLng(p(2)) <> 0)
  d.Bytes = CCur(p(3))
  Index = CLng(p(4))
  DirOf = True
End Function

'--- Describing ---

'The exFAT structure that holds a byte: False outside every exFAT volume.
Public Function ExDescribe(ByVal Pos As Currency, Info As STRUCT_INFO) As Boolean
  Dim v As Long, sec As Currency, c As Long, ci As Long, d As EX_DIR
  v = ExVolumeAt(Pos)
  If v < 0 Then Exit Function
  ExDescribe = True
  With ExVols(v)
    sec = DivFloor((Pos - .Start), .Bps)
    If sec < 12 Then
      DescribeBootRegion v, 0, CLng(sec), Info
    ElseIf sec < 24 Then
      DescribeBootRegion v, 12, CLng(sec - 12), Info
    ElseIf (sec >= .FatOffset) And (sec < (CCur(.FatOffset) + (CCur(.NumFats) * .FatLength))) Then
      DescribeFatSector v, sec, Info
    ElseIf sec >= .HeapOffset Then
      c = ExClusterAt(v, Pos)
      If c < 0 Then
        Info.Title = "exFAT: past the last cluster"
        Info.Where = VolWhere(v, sec)
        Info.Start = (.Start + (sec * .Bps))
        Info.Length = .Bps
      ElseIf InRun(v, .BitmapCluster, .BitmapNoFat, .BitmapBytes, c, ci) Then
        DescribeBitmap v, c, ci, Pos, Info
      ElseIf InRun(v, .UpcaseCluster, .UpcaseNoFat, .UpcaseBytes, c, ci) Then
        DescribeUpcase v, c, ci, Pos, Info
      ElseIf DirOf(v, c, d, ci) Then
        DescribeSet v, d, c, ci, Pos, Info
      Else
        DescribeCluster v, c, sec, Info
      End If
    Else
      Info.Title = "exFAT reserved sector"
      Info.Where = VolWhere(v, sec)
      Info.Start = (.Start + (sec * .Bps))
      Info.Length = .Bps
    End If
  End With
End Function

'"Volume sector 0 = disk sector 2 048" on a disk; "Sector 0" in a volume or an image of one.
Private Function VolWhere(ByVal v As Long, ByVal Sector As Currency) As String
  Dim ds As Currency
  With ExVols(v)
    If .OnDisk Then
      ds = DivFloor((.Start + (Sector * .Bps)), XReader.SectorSize)
      VolWhere = ("Volume sector " & NumText(Sector) & " = disk sector " & NumText(ds))
    Else
      VolWhere = ("Sector " & NumText(Sector))
    End If
  End With
End Function

'", entry 3 in cluster 5" for an entry's first byte.
Private Function EntryWhere(ByVal v As Long, ByVal Pos As Currency) As String
  Dim c As Long
  c = ExClusterAt(v, Pos)
  EntryWhere = VolWhere(v, DivFloor((Pos - ExVols(v).Start), ExVols(v).Bps))
  If c >= 0 Then EntryWhere = (EntryWhere & ", entry " & NumText(DivFloor((Pos - ExClusterPos(v, c)), 32)) & " in cluster " & NumText(c))
End Function

Private Sub Add(Info As STRUCT_INFO, ByVal v As Long, ByVal Pos As Currency, ByVal Length As Long, ByVal Name As String, ByVal Value As String)
  StructAddAt Info, Pos, Length, Name, Value, ExVols(v).Bps
End Sub

Private Sub SetJump(Info As STRUCT_INFO, ByVal Pos As Currency)
  Info.Fields(Info.FieldCount - 1).JumpPos = Pos
End Sub

'The checksum of a boot region's sectors 0 to 10 (Base 0 = the main region, 12 = the backup). False when
'they could not be read.
Private Function BootSum(ByVal v As Long, ByVal Base As Long, Sum As Long) As Boolean
  Dim b() As Byte
  With ExVols(v)
    If ReadBytes((.Start + (CCur(Base) * .Bps)), (11 * .Bps), b) = False Then Exit Function
    Sum = Sum32(b, (11 * .Bps), True)
  End With
  BootSum = True
End Function

'A sector of the main (Base 0) or backup (Base 12) boot region: Index 0 the boot sector, 1-8 the extended
'boot sectors, 9 the OEM parameters, 10 reserved, 11 the checksum sector.
Private Sub DescribeBootRegion(ByVal v As Long, ByVal Base As Long, ByVal Index As Long, Info As STRUCT_INFO)
  Dim b() As Byte, m() As Byte, p As Currency, bk As String, i As Long, d As Long, sum As Long, ok As Boolean
  Dim x As Currency, t As String, k As Long, stored As Long, n As Long
  With ExVols(v)
    p = (.Start + (CCur(Base + Index) * .Bps))
    Info.Start = p
    Info.Length = .Bps
    Info.Where = VolWhere(v, (Base + Index))
    If Base > 0 Then bk = "backup " Else bk = ""
    Info.Title = ("exFAT " & bk & "boot region, sector " & CStr(Index))
    If ReadBytes(p, .Bps, b) = False Then
      Info.Title = (Info.Title & " (could not be read)")
      Exit Sub
    End If
    n = .Bps
    Select Case Index
      Case 0
        Info.Title = ("exFAT " & bk & "boot sector")
        If Base > 0 Then
          d = -1
          If ReadBytes(.Start, n, m) Then
            For i = 0 To (n - 1)
              If (b(i) <> m(i)) And (i <> 106) And (i <> 107) And (i <> 112) Then
                d = i
                Exit For
              End If
            Next i
            If d < 0 Then t = "the same (volume flags and percent in use not compared)" Else t = ("differs at " & Hex3(d))
            Add Info, v, p, 0, "Compared with sector 0", t
            StructSetCheck Info, (d < 0), "differs"
            SetJump Info, .Start
          End If
        End If
        Add Info, v, p, 3, "Jump", HexBytes(b, 0, 3)
        StructSetCheck Info, ((b(0) = &HEB) And (b(1) = &H76) And (b(2) = &H90)), "should be EB 76 90"
        Add Info, v, (p + 3), 8, "File system name", AsciiText(b, 3, 8)
        ok = True
        For i = 11 To 63
          If b(i) <> 0 Then ok = False
        Next i
        If ok Then t = "53 zero bytes" Else t = "not all zero"
        Add Info, v, (p + 11), 53, "Must be zero", t
        StructSetCheck Info, ok, "should be all zero"
        x = U64(b, 64)
        Add Info, v, (p + 64), 8, "Partition offset", NumText(x)
        'A partition's start on the disk; 0 means "not given". Windows counts it from the start of the disk
        'also in a logical partition (run de-t16-2: 614 656); counted from the EBR, as FAT's hidden sectors
        'are (T1.5), it is accepted too.
        If .OnDisk Then
          If .EbrSector > 0 Then
            StructSetCheck Info, ((x = 0) Or (x = .StartSector) Or (x = (.StartSector - .EbrSector))), ("the volume starts at " & NumText(.StartSector) & ", " & NumText(.StartSector - .EbrSector) & " after its EBR")
          Else
            StructSetCheck Info, ((x = 0) Or (x = .StartSector)), ("the volume starts at " & NumText(.StartSector))
          End If
        End If
        x = U64(b, 72)
        t = (NumText(x) & " sectors")
        If (.Bps > 0) And (x <= Int(900000000000000@ / .Bps)) Then t = (t & " (" & SizeText(x * .Bps) & ")")
        Add Info, v, (p + 72), 8, "Volume length", t
        Add Info, v, (p + 80), 4, "FAT offset", NumText(U32(b, 80))
        SetJump Info, ExEntryPos(v, 0, 0)
        Add Info, v, (p + 84), 4, "FAT length", (NumText(U32(b, 84)) & " sectors")
        Add Info, v, (p + 88), 4, "Cluster heap offset", NumText(U32(b, 88))
        SetJump Info, ExClusterPos(v, 2)
        Add Info, v, (p + 92), 4, "Cluster count", NumText(U32(b, 92))
        Add Info, v, (p + 96), 4, "Root folder cluster", NumText(U32(b, 96))
        If (.RootCluster >= 2) And (.RootCluster <= (.ClusterCount + 1)) Then SetJump Info, ExClusterPos(v, .RootCluster)
        Add Info, v, (p + 100), 4, "Volume serial number", (HexBytesRev(b, 102, 2) & "-" & HexBytesRev(b, 100, 2))
        Add Info, v, (p + 104), 2, "File system revision", (CStr(b(105)) & "." & Format$(b(104), "00"))
        Add Info, v, (p + 106), 2, "Volume flags", (HexBytesRev(b, 106, 2) & VolumeFlagsText(U16(b, 106)))
        Add Info, v, (p + 108), 1, "Bytes per sector shift", (CStr(b(108)) & " (" & NumText(Pow2(b(108))) & " bytes)")
        Add Info, v, (p + 109), 1, "Sectors per cluster shift", (CStr(b(109)) & " (" & NumText(Pow2(b(109))) & " sectors, " & SizeText(CCur(Pow2(b(108))) * Pow2(b(109))) & ")")
        Add Info, v, (p + 110), 1, "Number of FATs", CStr(b(110))
        Add Info, v, (p + 111), 1, "Drive select", Hex2(b(111))
        If b(112) = &HFF Then t = "unknown" Else t = (CStr(b(112)) & " %")
        Add Info, v, (p + 112), 1, "Percent in use", t
        Add Info, v, (p + 113), 7, "Reserved", "7 bytes"
        Add Info, v, (p + 120), 390, "Boot code", "390 bytes"
        Add Info, v, (p + 510), 2, "Signature", (Hex2(b(510)) & " " & Hex2(b(511)))
        StructSetCheck Info, ((b(510) = &H55) And (b(511) = &HAA)), "should be 55 AA"
        If n > 512 Then Add Info, v, (p + 512), (n - 512), "Excess space", (NumText(n - 512) & " bytes")
        If BootSum(v, Base, sum) And ReadBytes((.Start + (CCur(Base + 11) * .Bps)), 4, m) Then
          stored = SLong32(m, 0)
          Add Info, v, p, 0, "Boot region checksum", ("sectors 0-10 give " & Hex8(sum) & ", sector 11 holds " & Hex8(stored))
          StructSetCheck Info, (sum = stored), "differs"
          SetJump Info, (.Start + (CCur(Base + 11) * .Bps))
        End If
      Case 1 To 8
        Info.Title = ("exFAT " & bk & "extended boot sector " & CStr(Index))
        Add Info, v, p, (n - 4), "Extended boot code", (NumText(n - 4) & " bytes")
        Add Info, v, (p + (n - 4)), 4, "Signature", HexBytes(b, (n - 4), 4)
        StructSetCheck Info, ((b(n - 4) = 0) And (b(n - 3) = 0) And (b(n - 2) = &H55) And (b(n - 1) = &HAA)), "should be 00 00 55 AA"
      Case 9
        Info.Title = ("exFAT " & bk & "OEM parameters")
        For k = 0 To 9
          ok = True
          For i = 0 To 15
            If b((k * 48) + i) <> 0 Then ok = False
          Next i
          If ok Then t = "unused" Else t = ("GUID " & GuidText(b, (k * 48)))
          Add Info, v, (p + (k * 48)), 48, ("Parameter " & CStr(k + 1)), t
        Next k
        Add Info, v, (p + 480), (n - 480), "Reserved", (NumText(n - 480) & " bytes")
      Case 10
        Info.Title = ("exFAT " & bk & "reserved boot sector")
        ok = True
        For i = 0 To (n - 1)
          If b(i) <> 0 Then ok = False
        Next i
        If ok Then t = "all zero" Else t = "not all zero"
        Add Info, v, p, n, "Reserved", t
      Case 11
        Info.Title = ("exFAT " & bk & "boot checksum sector")
        stored = SLong32(b, 0)
        Add Info, v, p, 4, "Checksum", Hex8(stored)
        If BootSum(v, Base, sum) Then StructSetCheck Info, (stored = sum), ("sectors 0-10 give " & Hex8(sum))
        ok = True
        For i = 4 To (n - 4) Step 4
          If SLong32(b, i) <> stored Then ok = False
        Next i
        Add Info, v, (p + 4), (n - 4), "Repeated", (NumText((n \ 4) - 1) & " more copies")
        StructSetCheck Info, ok, "not every copy is the same"
    End Select
  End With
End Sub

Private Function VolumeFlagsText(ByVal f As Long) As String
  Dim s As String
  If (f And 1) <> 0 Then s = ", second FAT active" Else s = ", first FAT active"
  If (f And 2) <> 0 Then s = (s & ", dirty")
  If (f And 4) <> 0 Then s = (s & ", media failure")
  If (f And 8) <> 0 Then s = (s & ", clear to zero")
  VolumeFlagsText = (" (" & Mid$(s, 3) & ")")
End Function

'One sector of a FAT: the entries in it.
Private Sub DescribeFatSector(ByVal v As Long, ByVal Sector As Currency, Info As STRUCT_INFO)
  Dim cp As Long, idx As Long, c As Long, x As Currency, nm As String, last As Long, per As Long, i As Long, t As String
  With ExVols(v)
    cp = CLng(Int(CDbl(Sector - .FatOffset) / .FatLength))
    idx = CLng((Sector - .FatOffset) - (CCur(cp) * .FatLength))
    Info.Start = (.Start + (Sector * .Bps))
    Info.Length = .Bps
    Info.Title = ("FAT " & CStr(cp + 1) & " of " & CStr(.NumFats) & ", sector " & NumText(idx + 1) & " of " & NumText(.FatLength))
    If (.NumFats > 1) And (cp = .ActiveFat) Then Info.Title = (Info.Title & " (active)")
    Info.Where = VolWhere(v, Sector)
    per = (.Bps \ 4)
    last = (.ClusterCount + 1)
    For i = 0 To (per - 1)
      If ((CCur(idx) * per) + i) > last Then Exit For
      c = ((idx * per) + i)
      x = ExFatValue(v, cp, c)
      If c = 0 Then
        nm = "Entry 0 (media)"
      ElseIf c = 1 Then
        nm = "Entry 1"
      Else
        nm = ("Cluster " & NumText(c))
      End If
      If c < 2 Then
        If x < 0 Then t = "(could not be read)" Else t = HexText(x)
        Add Info, v, ExEntryPos(v, cp, c), 4, nm, t
      Else
        Add Info, v, ExEntryPos(v, cp, c), 4, nm, ExValueText(v, x)
        If (x >= 2) And (x <= last) Then SetJump Info, ExEntryPos(v, cp, CLng(x))
      End If
    Next i
    If Info.FieldCount = 0 Then Add Info, v, Info.Start, .Bps, "Unused", "past the last cluster's entry"
  End With
End Sub

'One sector of the allocation bitmap: its runs of clusters in use and free.
Private Sub DescribeBitmap(ByVal v As Long, ByVal Cluster As Long, ByVal Index As Long, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim off As Currency, s0 As Currency, n As Long, b() As Byte, i As Long, cur As Long, a As Long, base As Currency
  Dim runs As Long, nb As Long, t As String
  With ExVols(v)
    off = ((CCur(Index) * .ClusterBytes) + (Pos - ExClusterPos(v, Cluster)))
    s0 = (DivFloor(off, .Bps) * .Bps)
    Info.Start = (Pos - (off - s0))
    Info.Length = .Bps
    Info.Where = (VolWhere(v, DivFloor((Info.Start - .Start), .Bps)) & ", cluster " & NumText(Cluster))
    If s0 >= .BitmapBytes Then
      Info.Title = "Allocation bitmap: past its length"
      Add Info, v, Info.Start, .Bps, "Unused", ("past the bitmap's " & NumText(.BitmapBytes) & " bytes")
      Exit Sub
    End If
    Info.Title = ("Allocation bitmap, sector " & NumText(DivFloor(s0, .Bps) + 1) & " of " & NumText(DivFloor((.BitmapBytes + (.Bps - 1)), .Bps)))
    n = .Bps
    If (s0 + n) > .BitmapBytes Then n = CLng(.BitmapBytes - s0)
    If ReadBytes(Info.Start, n, b) = False Then
      Info.Title = (Info.Title & " (could not be read)")
      Exit Sub
    End If
    base = ((s0 * 8) + 2)
    nb = (n * 8)
    If ((base + nb) - 1) > (CCur(.ClusterCount) + 1) Then nb = CLng(((CCur(.ClusterCount) + 1) - base) + 1)
    If nb < 0 Then nb = 0
    If nb > 0 Then Info.Title = (Info.Title & ": clusters " & NumText(base) & " to " & NumText((base + nb) - 1))
    Do While i < nb
      cur = BitOf(b, i)
      a = i
      Do While i < nb
        If BitOf(b, i) <> cur Then Exit Do
        i = (i + 1)
      Loop
      If runs >= MAX_RUNS Then
        Add Info, v, (Info.Start + (a \ 8)), ((((nb - 1) \ 8) - (a \ 8)) + 1), RunName((base + a), ((base + nb) - 1)), "more runs, not listed"
        Exit Do
      End If
      If cur = 1 Then t = "in use" Else t = "free"
      Add Info, v, (Info.Start + (a \ 8)), ((((i - 1) \ 8) - (a \ 8)) + 1), RunName((base + a), ((base + i) - 1)), t
      SetJump Info, ExClusterPos(v, CLng(base + a))
      runs = (runs + 1)
    Loop
    If nb < (n * 8) Then Add Info, v, (Info.Start + (nb \ 8)), (n - (nb \ 8)), "Past the last cluster", (NumText((n * 8) - nb) & " bits")
  End With
End Sub

Private Function BitOf(b() As Byte, ByVal i As Long) As Long
  If (b(i \ 8) And Pow2(i Mod 8)) <> 0 Then BitOf = 1
End Function

Private Function RunName(ByVal a As Currency, ByVal z As Currency) As String
  If a = z Then RunName = ("Cluster " & NumText(a)) Else RunName = ("Clusters " & NumText(a) & " to " & NumText(z))
End Function

'One sector of the up-case table: which character becomes which, a run of characters that stay as they
'are as one field.
Private Sub DescribeUpcase(ByVal v As Long, ByVal Cluster As Long, ByVal Index As Long, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim off As Currency, s0 As Long, e0 As Long, t() As Byte, ep() As Currency, n As Long, i As Long, ch As Long, w As Long
  Dim cnt As Long, gOn As Boolean, gPos As Long, gFrom As Long, fp As Long, fl As Long
  With ExVols(v)
    off = ((CCur(Index) * .ClusterBytes) + (Pos - ExClusterPos(v, Cluster)))
    Info.Where = (VolWhere(v, DivFloor((Pos - .Start), .Bps)) & ", cluster " & NumText(Cluster))
    If (.UpcaseBytes > MAX_UPCASE_BYTES) Or (off >= .UpcaseBytes) Then
      Info.Start = Pos
      Info.Length = 1
      If off >= .UpcaseBytes Then Info.Title = "Up-case table: past its length" Else Info.Title = "Up-case table (too large to show)"
      Exit Sub
    End If
    s0 = CLng(DivFloor(off, .Bps) * .Bps)
    Info.Start = (Pos - (off - s0))
    Info.Length = .Bps
    n = CLng(.UpcaseBytes)
    Info.Title = ("Up-case table, sector " & NumText((s0 \ .Bps) + 1) & " of " & NumText(((n + .Bps) - 1) \ .Bps))
    If ReadRun(v, .UpcaseCluster, .UpcaseNoFat, 0, (((n + 31) \ 32) * 32), t, ep) < n Then
      Info.Title = (Info.Title & " (could not be read)")
      Exit Sub
    End If
    e0 = (s0 + .Bps)
    If e0 > n Then e0 = n
    If s0 = 0 Then
      Add Info, v, Info.Start, 0, "Table checksum", ("computed " & Hex8(.UpcaseSumComputed) & ", the entry holds " & Hex8(.UpcaseSum))
      StructSetCheck Info, (.UpcaseSumComputed = .UpcaseSum), "differs"
    End If
  End With
  'Decoded from the start, to know which character the sector's first word is for.
  Do While (i + 1) < e0
    w = U16(t, i)
    If (w = &HFFFF&) And ((i + 3) < n) Then
      cnt = U16(t, (i + 2))
      If (i + 4) > s0 Then
        If gOn Then AddGroup Info, v, gPos, gFrom, ch, s0
        gOn = False
        fp = i
        fl = 4
        If fp < s0 Then
          fl = (fl - (s0 - fp))
          fp = s0
        End If
        If (fp + fl) > e0 Then fl = (e0 - fp)
        Add Info, v, (Info.Start + (fp - s0)), fl, ("U+" & Hex4(ch) & " to U+" & Hex4((ch + cnt) - 1)), ("stay as they are (FFFF, then the count " & NumText(cnt) & ")")
      End If
      ch = (ch + cnt)
      i = (i + 4)
    Else
      If i >= s0 Then
        If w = ch Then
          If gOn = False Then
            gOn = True
            gPos = i
            gFrom = ch
          End If
        Else
          If gOn Then AddGroup Info, v, gPos, gFrom, ch, s0
          gOn = False
          Add Info, v, (Info.Start + (i - s0)), 2, ("U+" & Hex4(ch) & CharText(ch)), ("U+" & Hex4(w) & CharText(w))
        End If
      End If
      ch = (ch + 1)
      i = (i + 2)
    End If
  Loop
  If gOn Then AddGroup Info, v, gPos, gFrom, ch, s0
End Sub

'Characters gFrom .. ToCh - 1 that the table lists as themselves, from table byte gPos.
Private Sub AddGroup(Info As STRUCT_INFO, ByVal v As Long, ByVal gPos As Long, ByVal gFrom As Long, ByVal ToCh As Long, ByVal s0 As Long)
  If (ToCh - 1) = gFrom Then
    Add Info, v, (Info.Start + (gPos - s0)), 2, ("U+" & Hex4(gFrom) & CharText(gFrom)), "itself"
  Else
    Add Info, v, (Info.Start + (gPos - s0)), ((ToCh - gFrom) * 2), ("U+" & Hex4(gFrom) & " to U+" & Hex4(ToCh - 1)), "themselves"
  End If
End Sub

Private Function CharText(ByVal ch As Long) As String
  If (ch >= 33) And (ch <= &HFFFF&) And (ch <> 127) And ((ch < &H80&) Or (ch > &H9F&)) And ((ch < &HD800&) Or (ch > &HDFFF&)) Then CharText = (" " & ChrW$(ch))
End Function

'The directory entry set that holds an entry of a folder (Cluster is its Index-th cluster).
Private Sub DescribeSet(ByVal v As Long, d As EX_DIR, ByVal Cluster As Long, ByVal Index As Long, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim off As Currency, k As Currency, from As Currency, total As Currency, b() As Byte, ep() As Currency, got As Long
  Dim cnt As Long, rel As Long, j As Long, s As Long, sc As Long, t As Long, n2 As Long
  With ExVols(v)
    off = ((CCur(Index) * .ClusterBytes) + (Pos - ExClusterPos(v, Cluster)))
  End With
  k = DivFloor(off, 32)
  'A set has at most 19 entries: 18 before the entry and 18 after it are enough.
  from = (k - 18)
  If from < 0 Then from = 0
  total = DivFloor(d.Bytes, 32)
  cnt = CLng((k + 19) - from)
  If (from + cnt) > total Then cnt = CLng(total - from)
  If cnt > 0 Then got = ReadRun(v, d.First, d.NoFat, (from * 32), (cnt * 32), b, ep)
  rel = CLng(k - from)
  cnt = (got \ 32)
  If rel >= cnt Then
    Info.Title = ("Folder " & d.Path & " (could not be read)")
    Info.Start = (Pos - (off - (k * 32)))
    Info.Length = 32
    Exit Sub
  End If
  'The set: from the nearest primary entry before it, when that one's secondary entries reach it.
  s = rel
  t = b(rel * 32)
  If (t <> 0) And ((t And &H40) <> 0) Then
    For j = (rel - 1) To 0 Step -1
      If (rel - j) > 18 Then Exit For
      t = b(j * 32)
      If t = 0 Then Exit For
      If (t And &H40) = 0 Then
        If (rel - j) <= SecondaryCount(b, (j * 32)) Then s = j
        Exit For
      End If
    Next j
  End If
  If (b(s * 32) And &H40) = 0 Then sc = SecondaryCount(b, (s * 32))
  Info.Start = ep(s)
  n2 = 1
  Do While (n2 <= sc) And ((s + n2) < cnt)
    If ep(s + n2) <> (ep(s) + (CCur(n2) * 32)) Then Exit Do
    n2 = (n2 + 1)
  Loop
  Info.Length = (n2 * 32)
  Info.Where = EntryWhere(v, ep(s))
  t = b(s * 32)
  Select Case t
    Case 0
      Info.Title = ("Unused entry in " & d.Path & " (the folder ends here)")
      Info.Length = 32
      Add Info, v, ep(s), 32, "Unused", "entry type 00"
    Case &H85, &H5
      DescribeFile v, b, ep, s, sc, cnt, d.Path, Info
    Case &H81, &H1
      Info.Title = "Allocation bitmap entry"
      If t = 1 Then Info.Title = (Info.Title & " (deleted)")
      DescribeBitmapEntry v, b, ep(s), (s * 32), Info
    Case &H82, &H2
      Info.Title = "Up-case table entry"
      If t = 2 Then Info.Title = (Info.Title & " (deleted)")
      DescribeUpcaseEntry v, b, ep(s), (s * 32), Info
    Case &H83, &H3
      DescribeLabelEntry v, b, ep(s), (s * 32), Info
    Case &HA0, &H20
      Info.Title = "Volume GUID entry"
      If t = &H20 Then Info.Title = (Info.Title & " (deleted)")
      DescribeGuidEntry v, b, ep(s), (s * 32), sc, ((s + sc) < cnt), Info
    Case Else
      If (t And &H80) <> 0 Then
        Info.Title = ("Entry of type " & Hex2(t) & " in " & d.Path)
      Else
        Info.Title = ("Unused entry (type " & Hex2(t) & ") in " & d.Path)
      End If
      Info.Length = 32
      Add Info, v, ep(s), 1, "Entry type", (Hex2(t) & EntryTypeText(t))
      Add Info, v, (ep(s) + 1), 31, "Data", "31 bytes"
  End Select
End Sub

'A primary entry's secondary entries: 0 for the bitmap, up-case table and volume label entries, whose
'byte 1 means something else.
Private Function SecondaryCount(b() As Byte, ByVal o As Long) As Long
  Select Case (b(o) And &H7F)
    Case 1, 2, 3
      SecondaryCount = 0
    Case Else
      SecondaryCount = b(o + 1)
  End Select
End Function

Private Function EntryTypeText(ByVal t As Long) As String
  Dim s As String
  If (t And &H40) <> 0 Then s = "secondary" Else s = "primary"
  If (t And &H20) <> 0 Then s = (s & ", benign") Else s = (s & ", critical")
  If (t And &H80) = 0 Then s = (s & ", not in use")
  EntryTypeText = (" (" & s & ")")
End Function

'A file entry set: the file entry, its stream extension, its name entries.
Private Sub DescribeFile(ByVal v As Long, b() As Byte, ep() As Currency, ByVal s As Long, ByVal sc As Long, ByVal cnt As Long, ByVal Path As String, Info As STRUCT_INFO)
  Dim o As Long, o2 As Long, p As Currency, j As Long, nm As String, nl As Long, names As Long, have As Long, f As Long
  Dim fc As Long, h As Long, a As Long, inUse As Boolean, tt As Long, kindText As String, ok As Boolean, need As Long, q As Long
  o = (s * 32)
  inUse = ((b(o) And &H80) <> 0)
  have = sc
  If (s + have) >= cnt Then have = ((cnt - 1) - s)
  For j = 2 To have
    If (b((s + j) * 32) And &H7F) = &H41 Then
      nm = (nm & NamePart(b, ((s + j) * 32), True))
      names = (names + 1)
    End If
  Next j
  If have >= 1 Then
    nl = b(o + 35)
    If Len(nm) > nl Then nm = Left$(nm, nl)
  End If
  a = U16(b, (o + 4))
  If (a And ATTR_DIRECTORY) <> 0 Then kindText = "Folder " Else kindText = "File "
  If inUse Then
    Info.Title = (kindText & nm & " in " & Path)
  Else
    Info.Title = ("Deleted " & LCase$(kindText) & nm & " in " & Path)
  End If
  p = ep(s)
  If inUse Then Add Info, v, p, 1, "Entry type", (Hex2(b(o)) & " (file)") Else Add Info, v, p, 1, "Entry type", (Hex2(b(o)) & " (file, not in use)")
  Add Info, v, (p + 1), 1, "Secondary count", CStr(sc)
  StructSetCheck Info, ((sc >= 2) And (sc <= 18)), "should be 2 to 18"
  Add Info, v, (p + 2), 2, "Set checksum", Hex4(U16(b, (o + 2)))
  If have = sc Then
    h = SetChecksum(b, o, (sc + 1))
    StructSetCheck Info, (h = U16(b, (o + 2))), ("the set gives " & Hex4(h))
  End If
  Add Info, v, (p + 4), 2, "Attributes", (HexBytesRev(b, (o + 4), 2) & AttrText(a))
  Add Info, v, (p + 6), 2, "Reserved", HexBytesRev(b, (o + 6), 2)
  Add Info, v, (p + 8), 4, "Created", TimeText(U32(b, (o + 8)), b(o + 20), b(o + 22), True)
  Add Info, v, (p + 12), 4, "Modified", TimeText(U32(b, (o + 12)), b(o + 21), b(o + 23), True)
  Add Info, v, (p + 16), 4, "Accessed", TimeText(U32(b, (o + 16)), -1, b(o + 24), True)
  Add Info, v, (p + 20), 1, "Created, 10 ms", CStr(b(o + 20))
  Add Info, v, (p + 21), 1, "Modified, 10 ms", CStr(b(o + 21))
  Add Info, v, (p + 22), 1, "Created, UTC offset", UtcText(b(o + 22))
  Add Info, v, (p + 23), 1, "Modified, UTC offset", UtcText(b(o + 23))
  Add Info, v, (p + 24), 1, "Accessed, UTC offset", UtcText(b(o + 24))
  Add Info, v, (p + 25), 7, "Reserved 2", "7 bytes"
  names = 0
  For j = 1 To have
    o2 = ((s + j) * 32)
    p = ep(s + j)
    tt = b(o2)
    If (j = 1) And ((tt And &H7F) = &H40) Then
      f = b(o2 + 1)
      Add Info, v, p, 1, "Stream extension", (Hex2(tt) & EntryTypeText(tt))
      Add Info, v, (p + 1), 1, "Flags", (Hex2(f) & StreamFlagsText(f))
      Add Info, v, (p + 2), 1, "Reserved 3", Hex2(b(o2 + 2))
      Add Info, v, (p + 3), 1, "Name length", CStr(b(o2 + 3))
      If have = sc Then
        need = ((b(o2 + 3) + 14) \ 15)
        ok = (b(o2 + 3) >= 1)
        For q = 2 To sc
          If (b((s + q) * 32) And &H7F) = &H41 Then names = (names + 1)
        Next q
        StructSetCheck Info, (ok And (names = need)), ("needs " & CStr(need) & " name entries, the set has " & CStr(names))
      End If
      Add Info, v, (p + 4), 2, "Name hash", Hex4(U16(b, (o2 + 4)))
      If ExVols(v).UpcaseLoaded And (Len(nm) = b(o2 + 3)) Then
        h = NameHash(v, nm)
        StructSetCheck Info, (h = U16(b, (o2 + 4))), ("the name gives " & Hex4(h))
      End If
      Add Info, v, (p + 6), 2, "Reserved 4", HexBytesRev(b, (o2 + 6), 2)
      Add Info, v, (p + 8), 8, "Valid data length", (NumText(U64(b, (o2 + 8))) & " bytes")
      Add Info, v, (p + 16), 4, "Reserved 5", HexBytesRev(b, (o2 + 16), 4)
      fc = ClusterOf(b, (o2 + 20))
      Add Info, v, (p + 20), 4, "First cluster", NumText(U32(b, (o2 + 20)))
      If (fc >= 2) And (fc <= (ExVols(v).ClusterCount + 1)) Then SetJump Info, ExClusterPos(v, fc)
      Add Info, v, (p + 24), 8, "Data length", (NumText(U64(b, (o2 + 24))) & " bytes")
    ElseIf (tt And &H7F) = &H41 Then
      Add Info, v, p, 32, ("File name " & CStr(j - 1)), NamePart(b, o2, False)
    Else
      Add Info, v, p, 32, ("Secondary entry " & CStr(j)), ("type " & Hex2(tt) & EntryTypeText(tt))
    End If
  Next j
End Sub

Private Function StreamFlagsText(ByVal f As Long) As String
  Dim s As String
  If (f And 1) <> 0 Then s = ", allocation possible"
  If (f And 2) <> 0 Then s = (s & ", no FAT chain")
  If Len(s) > 0 Then StreamFlagsText = (" (" & Mid$(s, 3) & ")")
End Function

Private Sub DescribeBitmapEntry(ByVal v As Long, b() As Byte, ByVal p As Currency, ByVal o As Long, Info As STRUCT_INFO)
  Dim fc As Long, need As Currency, t As String
  Info.Length = 32
  Add Info, v, p, 1, "Entry type", (Hex2(b(o)) & " (allocation bitmap)")
  If (b(o + 1) And 1) <> 0 Then t = " (for the second FAT)" Else t = " (for the first FAT)"
  Add Info, v, (p + 1), 1, "Bitmap flags", (Hex2(b(o + 1)) & t)
  Add Info, v, (p + 2), 18, "Reserved", "18 bytes"
  fc = ClusterOf(b, (o + 20))
  Add Info, v, (p + 20), 4, "First cluster", NumText(U32(b, (o + 20)))
  If (fc >= 2) And (fc <= (ExVols(v).ClusterCount + 1)) Then SetJump Info, ExClusterPos(v, fc)
  need = DivFloor((CCur(ExVols(v).ClusterCount) + 7), 8)
  Add Info, v, (p + 24), 8, "Data length", (NumText(U64(b, (o + 24))) & " bytes")
  StructSetCheck Info, (U64(b, (o + 24)) >= need), ("one bit per cluster needs " & NumText(need) & " bytes")
End Sub

Private Sub DescribeUpcaseEntry(ByVal v As Long, b() As Byte, ByVal p As Currency, ByVal o As Long, Info As STRUCT_INFO)
  Dim fc As Long
  Info.Length = 32
  Add Info, v, p, 1, "Entry type", (Hex2(b(o)) & " (up-case table)")
  Add Info, v, (p + 1), 3, "Reserved", HexBytes(b, (o + 1), 3)
  Add Info, v, (p + 4), 4, "Table checksum", Hex8(SLong32(b, (o + 4)))
  fc = ClusterOf(b, (o + 20))
  With ExVols(v)
    If .UpcaseLoaded And (fc = .UpcaseCluster) Then StructSetCheck Info, (SLong32(b, (o + 4)) = .UpcaseSumComputed), ("the table gives " & Hex8(.UpcaseSumComputed))
  End With
  Add Info, v, (p + 8), 12, "Reserved 2", "12 bytes"
  Add Info, v, (p + 20), 4, "First cluster", NumText(U32(b, (o + 20)))
  If (fc >= 2) And (fc <= (ExVols(v).ClusterCount + 1)) Then SetJump Info, ExClusterPos(v, fc)
  Add Info, v, (p + 24), 8, "Data length", (NumText(U64(b, (o + 24))) & " bytes")
End Sub

Private Sub DescribeLabelEntry(ByVal v As Long, b() As Byte, ByVal p As Currency, ByVal o As Long, Info As STRUCT_INFO)
  Dim n As Long, j As Long, s As String
  n = b(o + 1)
  For j = 0 To (n - 1)
    If j > 10 Then Exit For
    s = (s & ChrW$(U16(b, ((o + 2) + (j * 2)))))
  Next j
  If (b(o) And &H80) <> 0 Then Info.Title = ("Volume label: " & s) Else Info.Title = ("Volume label (deleted): " & s)
  Info.Length = 32
  Add Info, v, p, 1, "Entry type", (Hex2(b(o)) & " (volume label)")
  Add Info, v, (p + 1), 1, "Character count", CStr(n)
  StructSetCheck Info, (n <= 11), "should be 0 to 11"
  Add Info, v, (p + 2), 22, "Volume label", s
  Add Info, v, (p + 24), 8, "Reserved", "8 bytes"
End Sub

Private Sub DescribeGuidEntry(ByVal v As Long, b() As Byte, ByVal p As Currency, ByVal o As Long, ByVal sc As Long, ByVal Whole As Boolean, Info As STRUCT_INFO)
  Dim h As Long
  Add Info, v, p, 1, "Entry type", (Hex2(b(o)) & " (volume GUID)")
  Add Info, v, (p + 1), 1, "Secondary count", CStr(sc)
  Add Info, v, (p + 2), 2, "Set checksum", Hex4(U16(b, (o + 2)))
  If Whole Then
    h = SetChecksum(b, o, (sc + 1))
    StructSetCheck Info, (h = U16(b, (o + 2))), ("the set gives " & Hex4(h))
  End If
  Add Info, v, (p + 4), 2, "Flags", HexBytesRev(b, (o + 4), 2)
  Add Info, v, (p + 6), 16, "Volume GUID", GuidText(b, (o + 6))
  Add Info, v, (p + 22), 10, "Reserved", "10 bytes"
End Sub

'A data cluster that is not the bitmap's, the up-case table's or a folder's.
Private Sub DescribeCluster(ByVal v As Long, ByVal c As Long, ByVal Sector As Currency, Info As STRUCT_INFO)
  Dim x As Currency, p As Currency, u As Long, bp As Currency, t As String
  p = ExClusterPos(v, c)
  x = ExFatValue(v, ExVols(v).ActiveFat, c)
  u = ExBitmapBit(v, c)
  Info.Start = p
  Info.Length = ExVols(v).ClusterBytes
  Select Case u
    Case 1
      Info.Title = ("Cluster " & NumText(c) & " (in use)")
      t = "1 (in use)"
    Case 0
      Info.Title = ("Cluster " & NumText(c) & " (free)")
      t = "0 (free)"
    Case Else
      Info.Title = ("Cluster " & NumText(c))
      t = "(could not be read)"
  End Select
  Info.Where = VolWhere(v, Sector)
  Add Info, v, p, 0, "Allocation bitmap", t
  bp = BitmapBytePos(v, c)
  If bp >= 0 Then SetJump Info, bp
  Add Info, v, p, 0, "FAT entry", ExValueText(v, x)
  SetJump Info, ExEntryPos(v, ExVols(v).ActiveFat, c)
  If (x >= 2) And (x <= (ExVols(v).ClusterCount + 1)) Then
    Add Info, v, p, 0, "Next cluster", NumText(x)
    SetJump Info, ExClusterPos(v, CLng(x))
  End If
End Sub

'--- Checksums, names, times ---

'The 32-bit checksum of the boot region (Boot: bytes 106, 107 and 112 left out) and of the up-case table:
'each byte added to the sum rotated right by one bit.
Private Function Sum32(b() As Byte, ByVal n As Long, ByVal Boot As Boolean) As Long
  Dim i As Long, c As Long, r As Long
  For i = 0 To (n - 1)
    If Not (Boot And ((i = 106) Or (i = 107) Or (i = 112))) Then
      r = (c And 1)
      c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF)
      If r <> 0 Then c = (c Or &H80000000)
      c = AddU32(c, b(i))
    End If
  Next i
  Sum32 = c
End Function

'c + x (0-255) as unsigned 32-bit numbers, the carry dropped.
Private Function AddU32(ByVal c As Long, ByVal x As Long) As Long
  If (c >= 0) And (c > (&H7FFFFFFF - x)) Then
    AddU32 = ((((c - &H7FFFFFFF) - 1) + x) Or &H80000000)
  Else
    AddU32 = (c + x)
  End If
End Function

'The 16-bit checksum of an entry set of Count entries: as Sum32, its own bytes 2 and 3 left out.
Private Function SetChecksum(b() As Byte, ByVal o As Long, ByVal Count As Long) As Long
  Dim i As Long, c As Long
  For i = 0 To ((Count * 32) - 1)
    If (i <> 2) And (i <> 3) Then c = ((((c And 1) * &H8000&) + (c \ 2)) + b(o + i)) And &HFFFF&
  Next i
  SetChecksum = c
End Function

'The name hash: the 16-bit checksum of the name's up-case characters, low byte first.
Private Function NameHash(ByVal v As Long, ByVal Name As String) As Long
  Dim i As Long, u As Long, h As Long
  For i = 1 To Len(Name)
    u = (AscW(Mid$(Name, i, 1)) And &HFFFF&)
    u = (ExVols(v).Up(u) And &HFFFF&)
    h = ((((h And 1) * &H8000&) + (h \ 2)) + (u And &HFF)) And &HFFFF&
    h = ((((h And 1) * &H8000&) + (h \ 2)) + (u \ 256)) And &HFFFF&
  Next i
  NameHash = h
End Function

'The 15 characters of a name entry: Raw all of them, else up to the first 0.
Private Function NamePart(b() As Byte, ByVal o As Long, ByVal Raw As Boolean) As String
  Dim i As Long, ch As Long, s As String
  For i = 0 To 14
    ch = U16(b, ((o + 2) + (i * 2)))
    If (ch = 0) And (Raw = False) Then Exit For
    s = (s & ChrW$(ch))
  Next i
  NamePart = s
End Function

Private Function AttrText(ByVal a As Long) As String
  Dim s As String
  If (a And ATTR_READONLY) <> 0 Then s = (s & ", read-only")
  If (a And ATTR_HIDDEN) <> 0 Then s = (s & ", hidden")
  If (a And ATTR_SYSTEM) <> 0 Then s = (s & ", system")
  If (a And ATTR_DIRECTORY) <> 0 Then s = (s & ", folder")
  If (a And ATTR_ARCHIVE) <> 0 Then s = (s & ", archive")
  If Len(s) > 0 Then AttrText = (" (" & Mid$(s, 3) & ")")
End Function

'A timestamp (date in the high 16 bits, time in the low 16, as FAT's) with its 10 ms units (-1 = none);
'WithUtc: its UTC offset after it.
Private Function TimeText(ByVal Stamp As Currency, ByVal Ms10 As Long, ByVal Utc As Long, ByVal WithUtc As Boolean) As String
  Dim d As Long, t As Long, s As String
  d = CLng(Int(CDbl(Stamp) / 65536))
  t = CLng(Stamp - (CCur(d) * 65536))
  s = DateTimeText(d, t, Ms10)
  If WithUtc And (d <> 0) Then s = (s & " (" & UtcText(Utc) & ")")
  TimeText = s
End Function

'"UTC+01:00": bit 7 says the offset is given, bits 0-6 are a signed count of 15 minutes.
Private Function UtcText(ByVal x As Long) As String
  Dim m As Long, s As String
  If (x And &H80) = 0 Then
    UtcText = "no UTC offset"
    Exit Function
  End If
  m = (x And &H7F)
  If m >= 64 Then m = (m - 128)
  m = (m * 15)
  If m < 0 Then s = "UTC-" Else s = "UTC+"
  UtcText = (s & Format$((Abs(m) \ 60), "00") & ":" & Format$((Abs(m) Mod 60), "00"))
End Function

'"2026-12-17 14:03:22", with Hundredths (0-199) "...:23.45"; Time -1 = the date alone.
Private Function DateTimeText(ByVal D As Long, ByVal T As Long, ByVal Hundredths As Long) As String
  Dim s As String, sec As Long
  If D = 0 Then
    DateTimeText = "none"
    Exit Function
  End If
  s = (CStr(1980 + (D \ 512)) & "-" & Format$(((D \ 32) And 15), "00") & "-" & Format$((D And 31), "00"))
  If T >= 0 Then
    sec = ((T And 31) * 2)
    If Hundredths >= 0 Then sec = (sec + (Hundredths \ 100))
    s = (s & " " & Format$((T \ 2048), "00") & ":" & Format$(((T \ 32) And 63), "00") & ":" & Format$(sec, "00"))
    If Hundredths >= 0 Then s = (s & "." & Format$((Hundredths Mod 100), "00"))
  End If
  DateTimeText = s
End Function

'--- Numbers ---

Private Function Pow2(ByVal n As Long) As Long
  Dim i As Long, x As Long
  If (n < 0) Or (n > 30) Then Exit Function
  x = 1
  For i = 1 To n
    x = (x * 2)
  Next i
  Pow2 = x
End Function

'A 16-bit value as an Integer (signed), and back.
Private Function IntOf(ByVal x As Long) As Integer
  If x > 32767 Then IntOf = CInt(x - 65536) Else IntOf = CInt(x)
End Function

Private Function ClusterOf(b() As Byte, ByVal o As Long) As Long
  If U32(b, o) <= 2147483647@ Then ClusterOf = CLng(U32(b, o))
End Function

Private Function U16(b() As Byte, ByVal o As Long) As Long
  U16 = (b(o) + (b(o + 1) * 256&))
End Function

Private Function U32(b() As Byte, ByVal o As Long) As Currency
  U32 = (((CCur(b(o)) + (CCur(b(o + 1)) * 256)) + (CCur(b(o + 2)) * 65536)) + (CCur(b(o + 3)) * 16777216))
End Function

'An unsigned 64-bit number; Currency holds up to 2^63 / 10 000, so a larger one becomes that maximum.
Private Function U64(b() As Byte, ByVal o As Long) As Currency
  Dim hi As Currency
  hi = U32(b, (o + 4))
  If hi > 214747 Then
    U64 = 922337203685477@
  Else
    U64 = (U32(b, o) + (hi * 4294967296@))
  End If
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

Private Function Hex4(ByVal x As Long) As String
  Hex4 = Hex$(x)
  If Len(Hex4) < 4 Then Hex4 = Right$(("000" & Hex4), 4)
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
  If (XReader Is Nothing) Or (n <= 0) Then Exit Function
  ss = XReader.SectorSize
  first = DivFloor(Pos, ss)
  skip = CLng(Pos - (first * ss))
  cnt = (((skip + n) + (ss - 1)) \ ss)
  If XReader.ReadSectors(first, cnt, buf, e) <> cnt Then Exit Function
  For i = 0 To (cnt - 1)
    If e(i) <> 0 Then Exit Function
  Next i
  ReDim b(0 To (n - 1))
  EX_CopyMemory b(0), buf(skip), n
  ReadBytes = True
End Function

'Bytes through a cache of one block (Which 0: the FAT, 1: the allocation bitmap), so that following a
'chain or testing bits reads each block once.
Private Function CachedBytes(ByVal Which As Long, ByVal Pos As Currency, ByVal n As Long, b() As Byte) As Boolean
  Dim bs As Currency, ln As Currency
  With XCache(Which)
    If (.Start < 0) Or (Pos < .Start) Or ((Pos + n) > (.Start + .Length)) Then
      bs = (DivFloor(Pos, CACHE_BYTES) * CACHE_BYTES)
      ln = CACHE_BYTES
      If (bs + ln) > XReader.Size Then ln = (XReader.Size - bs)
      .Start = -1
      If (ln < n) Or (ReadBytes(bs, CLng(ln), .Data) = False) Then
        CachedBytes = ReadBytes(Pos, n, b)
        Exit Function
      End If
      .Start = bs
      .Length = CLng(ln)
      If (Pos + n) > (.Start + .Length) Then
        CachedBytes = ReadBytes(Pos, n, b)
        Exit Function
      End If
    End If
    ReDim b(0 To (n - 1))
    EX_CopyMemory b(0), .Data(CLng(Pos - .Start)), n
  End With
  CachedBytes = True
End Function
