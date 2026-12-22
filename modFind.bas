Attribute VB_Name = "modFind"
Option Explicit

'Find (WORKPLAN T1.8): hex bytes or text (ANSI or UTF-16, with or without case) forward or backward from a
'position, over the whole source. The search runs in steps: the window calls FindStep again and again and
'stays responsive between the steps (frmMain.RunFind); ReadTest calls it in a loop.
'  - Forward finds the first match that starts at From or later; backward the last one that starts before
'    From. A match lies wholly inside the source (a file's last, partial sector counts only up to its end).
'  - Matches across sector boundaries are found: every chunk read is searched together with the last bytes
'    of the chunk before it (the pattern's length less one).
'  - A text in UTF-16 is found at any byte offset, even or odd.
'  - Without case, ANSI text is compared through CharLowerBuffA (the system's ANSI code page) and UTF-16
'    text through CharLowerBuffW, one character at a time.
'  - A sector that cannot be read (DiskReader gives it as zeros) holds no match: a match over it is passed
'    over, and FindBadSectors counts it.

Public Enum FindKind
  fkHex = 0
  fkAnsi = 1
  fkUtf16 = 2
End Enum

Public Const FIND_BUSY As Long = 0
Public Const FIND_FOUND As Long = 1
Public Const FIND_NOT_FOUND As Long = 2
Public Const FIND_MAX_BYTES As Long = 1024    'the longest pattern, in bytes

Private Const CHUNK_BYTES As Long = 1048576   'read per step

Private Declare Function FD_CharLowerBuffA Lib "user32" Alias "CharLowerBuffA" (lpsz As Any, ByVal cchLength As Long) As Long
Private Declare Function FD_CharLowerBuffW Lib "user32" Alias "CharLowerBuffW" (lpsz As Any, ByVal cchLength As Long) As Long
Private Declare Function FD_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long
Private Declare Sub FD_CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Public FindResult As Currency       'the match's first byte (FIND_FOUND)
Public FindLength As Long           'the pattern's length in bytes
Public FindBadSectors As Long       'sectors that could not be read in this search
Public FindPatternText As String    'the pattern as a message names it: 55 AA, text "abc", UTF-16 text "abc"

'The pattern
Private m_Pat() As Byte             'its bytes; folded (lower case) when case is ignored in ANSI text
Private m_PatW() As Integer         'its UTF-16 characters, folded (m_Fold = 2)
Private m_Fold As Long              '0 = bytes as they are, 1 = ANSI bytes folded, 2 = UTF-16 characters folded
Private m_Fold8(0 To 255) As Byte
Private m_Fold16() As Integer       '0 To 65535, made on first use
Private m_Fold16Made As Boolean

'The search
Private m_Reader As DiskReader
Private m_Forward As Boolean
Private m_From As Currency
Private m_End As Currency           'bytes in the source
Private m_SS As Long
Private m_Sector As Currency        'forward: the next sector to read; backward: the sector after the next chunk
Private m_FirstSector As Currency   'where the search started reading (for the progress)
Private m_HiLimit As Currency       'backward: the bytes from here on are not searched
Private m_Carry() As Byte           'the bytes of the last chunk that a match starting in the next one may need
Private m_CarryLen As Long
Private m_Bad() As Currency
Private m_BadCount As Long

'--- The pattern ---

'Sets the pattern. Hex: pairs of hex digits, spaces between them allowed ("55 AA", "55AA"). Text: the
'characters as typed. False, with the reason in ErrText, when it cannot be searched.
Public Function FindSetPattern(ByVal Kind As FindKind, ByVal Text As String, ByVal MatchCase As Boolean, ErrText As String) As Boolean
  Dim b() As Byte, n As Long, i As Long, ch As String
  ErrText = ""
  FindLength = 0
  Select Case Kind
    Case fkHex
      If Not ParseHexBytes(Text, b, n, ErrText) Then Exit Function
      m_Fold = 0
      FindPatternText = HexBytesText(b, n)
    Case fkAnsi, fkUtf16
      If Len(Text) = 0 Then
        ErrText = "Type the text to find."
        Exit Function
      End If
      If Kind = fkAnsi Then
        For i = 1 To Len(Text)
          ch = Mid$(Text, i, 1)
          If StrConv(StrConv(ch, vbFromUnicode), vbUnicode) <> ch Then
            ErrText = ("The character """ & ch & """ has no ANSI code here: search the text as UTF-16.")
            Exit Function
          End If
        Next i
        b = StrConv(Text, vbFromUnicode)
        FindPatternText = ("text """ & Text & """")
      Else
        b = Text
        FindPatternText = ("UTF-16 text """ & Text & """")
      End If
      n = (UBound(b) + 1)
      If MatchCase Then
        m_Fold = 0
      ElseIf Kind = fkAnsi Then
        m_Fold = 1
      Else
        m_Fold = 2
      End If
      If Not MatchCase Then FindPatternText = (FindPatternText & " (any case)")
  End Select
  If n > FIND_MAX_BYTES Then
    ErrText = ("The pattern is " & CStr(n) & " bytes long; at most " & CStr(FIND_MAX_BYTES) & " can be searched.")
    Exit Function
  End If
  m_Pat = b
  If m_Fold = 1 Then
    MakeFold8
    For i = 0 To (n - 1)
      m_Pat(i) = m_Fold8(m_Pat(i))
    Next i
  ElseIf m_Fold = 2 Then
    MakeFold16
    ReDim m_PatW(0 To ((n \ 2) - 1))
    For i = 0 To ((n \ 2) - 1)
      m_PatW(i) = m_Fold16(CLng(m_Pat(2 * i)) Or (CLng(m_Pat((2 * i) + 1)) * 256&))
    Next i
  End If
  FindLength = n
  FindSetPattern = True
End Function

'"55 AA", "55AA", "55 aa": the bytes. False with the reason when it is not hex bytes.
Private Function ParseHexBytes(ByVal Text As String, b() As Byte, n As Long, ErrText As String) As Boolean
  Dim t As String, i As Long, d1 As Long, d2 As Long
  t = Replace$(Replace$(Replace$(Trim$(Text), " ", ""), vbTab, ""), Chr$(160), "")
  If Len(t) = 0 Then
    ErrText = "Type the bytes to find in hex, for example 55 AA."
    Exit Function
  End If
  For i = 1 To Len(t)
    If InStr("0123456789ABCDEF", UCase$(Mid$(t, i, 1))) = 0 Then
      ErrText = ("""" & Mid$(t, i, 1) & """ is not a hex digit: write the bytes as 55 AA.")
      Exit Function
    End If
  Next i
  If (Len(t) Mod 2) <> 0 Then
    ErrText = "A byte is two hex digits: the number of digits is odd."
    Exit Function
  End If
  n = (Len(t) \ 2)
  ReDim b(0 To (n - 1))
  For i = 0 To (n - 1)
    d1 = (InStr("0123456789ABCDEF", UCase$(Mid$(t, ((2 * i) + 1), 1))) - 1)
    d2 = (InStr("0123456789ABCDEF", UCase$(Mid$(t, ((2 * i) + 2), 1))) - 1)
    b(i) = CByte((d1 * 16) + d2)
  Next i
  ParseHexBytes = True
End Function

'The bytes as "55 AA ..." (at most 16 shown).
Private Function HexBytesText(b() As Byte, ByVal n As Long) As String
  Dim i As Long, s As String
  For i = 0 To (n - 1)
    If i = 16 Then
      s = (s & " ...")
      Exit For
    End If
    If i > 0 Then s = (s & " ")
    s = (s & Right$(("0" & Hex$(b(i))), 2))
  Next i
  HexBytesText = s
End Function

Private Sub MakeFold8()
  Dim i As Long
  For i = 0 To 255
    m_Fold8(i) = CByte(i)
  Next i
  Call FD_CharLowerBuffA(m_Fold8(0), 256&)
End Sub

Private Sub MakeFold16()
  Dim i As Long
  If m_Fold16Made Then Exit Sub
  ReDim m_Fold16(0 To 65535)
  For i = 0 To 65535
    If i < 32768 Then m_Fold16(i) = CInt(i) Else m_Fold16(i) = CInt(i - 65536)
  Next i
  Call FD_CharLowerBuffW(m_Fold16(0), 65536)
  m_Fold16Made = True
End Sub

'--- The search ---

'Starts a search of Reader's source for the pattern set last: forward from From (a match there counts), or
'backward from From (a match must start before it).
Public Sub FindStart(Reader As DiskReader, ByVal From As Currency, ByVal Forward As Boolean)
  Set m_Reader = Reader
  m_SS = Reader.SectorSize
  m_End = (Reader.SectorCount * m_SS)
  If Reader.Size < m_End Then m_End = Reader.Size
  m_Forward = Forward
  If From < 0 Then From = 0
  If From > m_End Then From = m_End
  m_From = From
  m_CarryLen = 0
  m_BadCount = 0
  FindBadSectors = 0
  FindResult = -1
  If m_SS <= 0 Then
    m_Sector = 0
  ElseIf Forward Then
    m_Sector = Int(From / m_SS)
  Else
    m_HiLimit = (From + (FindLength - 1))
    If m_HiLimit > m_End Then m_HiLimit = m_End
    m_Sector = Int(m_HiLimit / m_SS)
    If (m_Sector * m_SS) < m_HiLimit Then m_Sector = (m_Sector + 1)
  End If
  m_FirstSector = m_Sector
End Sub

'Searches on for about MaxMs milliseconds (at least one chunk). Returns FIND_FOUND (FindResult holds the
'match), FIND_NOT_FOUND (the search reached the source's end or start), or FIND_BUSY (call again).
Public Function FindStep(ByVal MaxMs As Long) As Long
  Dim t0 As Long, r As Long
  t0 = FD_GetTickCount()
  Do
    If (FindLength = 0) Or (m_SS <= 0) Or (m_Reader Is Nothing) Then
      r = FIND_NOT_FOUND
    ElseIf m_Forward Then
      r = StepForward()
    Else
      r = StepBackward()
    End If
    If r <> FIND_BUSY Then
      FindBadSectors = m_BadCount
      FindStep = r
      Exit Function
    End If
  Loop While ((FD_GetTickCount() - t0) < MaxMs)
  FindBadSectors = m_BadCount
  FindStep = FIND_BUSY
End Function

'The sector the search reads next (forward), or the one under its next chunk (backward).
Public Property Get FindSector() As Currency
  FindSector = m_Sector
End Property

'How far the search has come, 0 to 1.
Public Function FindProgress() As Double
  Dim total As Double
  If m_SS <= 0 Then Exit Function
  If m_Forward Then
    total = (CDbl(m_Reader.SectorCount) - CDbl(m_FirstSector))
    If total > 0 Then FindProgress = ((CDbl(m_Sector) - CDbl(m_FirstSector)) / total)
  Else
    total = CDbl(m_FirstSector)
    If total > 0 Then FindProgress = ((total - CDbl(m_Sector)) / total)
  End If
  If FindProgress > 1 Then FindProgress = 1
End Function

Private Function StepForward() As Long
  Dim n As Long, got As Long, buf() As Byte, errs() As Long, w() As Byte, wLen As Long, dataLen As Long
  Dim wBase As Currency, dataPos As Currency, i0 As Long, i1 As Long, i As Long, k As Long, c As Long
  dataPos = (m_Sector * m_SS)
  If dataPos >= m_End Then
    StepForward = FIND_NOT_FOUND
    Exit Function
  End If
  n = (CHUNK_BYTES \ m_SS)
  If n < 1 Then n = 1
  got = m_Reader.ReadSectors(m_Sector, n, buf, errs)
  If got <= 0 Then
    StepForward = FIND_NOT_FOUND
    Exit Function
  End If
  For k = 0 To (got - 1)
    If errs(k) <> 0 Then AddBad (m_Sector + k)
  Next k
  'The bytes searched: the carry, then this chunk up to the source's end.
  dataLen = (got * m_SS)
  If (dataPos + dataLen) > m_End Then dataLen = CLng(m_End - dataPos)
  wLen = (m_CarryLen + dataLen)
  wBase = (dataPos - m_CarryLen)
  ReDim w(0 To (wLen - 1))
  If m_CarryLen > 0 Then FD_CopyMemory w(0), m_Carry(0), m_CarryLen
  FD_CopyMemory w(m_CarryLen), buf(0), dataLen
  If m_From > wBase Then i0 = CLng(m_From - wBase) Else i0 = 0
  i1 = (wLen - FindLength)
  Do While i0 <= i1
    i = Scan(w, i0, i1, 1)
    If i < 0 Then Exit Do
    If Not OverBad(wBase + i) Then
      FindResult = (wBase + i)
      StepForward = FIND_FOUND
      Exit Function
    End If
    i0 = (i + 1)
  Loop
  'Keep the last bytes: a match that starts there ends in the next chunk.
  c = (FindLength - 1)
  If c > wLen Then c = wLen
  m_CarryLen = c
  If c > 0 Then
    ReDim m_Carry(0 To (c - 1))
    FD_CopyMemory m_Carry(0), w(wLen - c), c
  End If
  m_Sector = (m_Sector + got)
  StepForward = FIND_BUSY
End Function

Private Function StepBackward() As Long
  Dim n As Long, got As Long, buf() As Byte, errs() As Long, w() As Byte, wLen As Long, dataLen As Long
  Dim first As Currency, wBase As Currency, i0 As Long, i1 As Long, i As Long, k As Long, c As Long
  If m_Sector <= 0 Then
    StepBackward = FIND_NOT_FOUND
    Exit Function
  End If
  n = (CHUNK_BYTES \ m_SS)
  If n < 1 Then n = 1
  first = (m_Sector - n)
  If first < 0 Then
    first = 0
    n = CLng(m_Sector)
  End If
  got = m_Reader.ReadSectors(first, n, buf, errs)
  If got <= 0 Then
    StepBackward = FIND_NOT_FOUND
    Exit Function
  End If
  For k = 0 To (got - 1)
    If errs(k) <> 0 Then AddBad (first + k)
  Next k
  'The bytes searched: this chunk (up to the limit: in the first step it may reach past it), then the carry.
  wBase = (first * m_SS)
  dataLen = (got * m_SS)
  If (wBase + dataLen) > m_HiLimit Then dataLen = CLng(m_HiLimit - wBase)
  If dataLen < 0 Then dataLen = 0
  wLen = (dataLen + m_CarryLen)
  If wLen > 0 Then
    ReDim w(0 To (wLen - 1))
    If dataLen > 0 Then FD_CopyMemory w(0), buf(0), dataLen
    If m_CarryLen > 0 Then FD_CopyMemory w(dataLen), m_Carry(0), m_CarryLen
    i0 = 0
    i1 = (wLen - FindLength)
    If (m_From - 1 - wBase) < i1 Then i1 = CLng(m_From - 1 - wBase)
    Do While i1 >= i0
      i = Scan(w, i1, i0, -1)
      If i < 0 Then Exit Do
      If Not OverBad(wBase + i) Then
        FindResult = (wBase + i)
        StepBackward = FIND_FOUND
        Exit Function
      End If
      i1 = (i - 1)
    Loop
    'Keep the first bytes: a match that starts in the chunk below ends here.
    c = (FindLength - 1)
    If c > wLen Then c = wLen
    m_CarryLen = c
    If c > 0 Then
      ReDim m_Carry(0 To (c - 1))
      FD_CopyMemory m_Carry(0), w(0), c
    End If
  End If
  m_Sector = first
  StepBackward = FIND_BUSY
End Function

'The first match in w() whose start index runs from iFrom to iTo in steps of Stp (1 or -1), or -1. The
'caller makes sure that a match at every such index lies wholly in w().
Private Function Scan(w() As Byte, ByVal iFrom As Long, ByVal iTo As Long, ByVal Stp As Long) As Long
  Dim i As Long, k As Long, b0 As Byte, u0 As Integer, n As Long, nw As Long
  Scan = -1
  n = FindLength
  Select Case m_Fold
    Case 0
      b0 = m_Pat(0)
      For i = iFrom To iTo Step Stp
        If w(i) = b0 Then
          For k = 1 To (n - 1)
            If w(i + k) <> m_Pat(k) Then Exit For
          Next k
          If k >= n Then
            Scan = i
            Exit Function
          End If
        End If
      Next i
    Case 1
      b0 = m_Pat(0)
      For i = iFrom To iTo Step Stp
        If m_Fold8(w(i)) = b0 Then
          For k = 1 To (n - 1)
            If m_Fold8(w(i + k)) <> m_Pat(k) Then Exit For
          Next k
          If k >= n Then
            Scan = i
            Exit Function
          End If
        End If
      Next i
    Case 2
      u0 = m_PatW(0)
      nw = (n \ 2)
      For i = iFrom To iTo Step Stp
        If m_Fold16(CLng(w(i)) Or (CLng(w(i + 1)) * 256&)) = u0 Then
          For k = 1 To (nw - 1)
            If m_Fold16(CLng(w(i + (2 * k))) Or (CLng(w(i + (2 * k) + 1)) * 256&)) <> m_PatW(k) Then Exit For
          Next k
          If k >= nw Then
            Scan = i
            Exit Function
          End If
        End If
      Next i
  End Select
End Function

Private Sub AddBad(ByVal Sector As Currency)
  If m_BadCount = 0 Then
    ReDim m_Bad(0 To 15)
  ElseIf m_BadCount > UBound(m_Bad) Then
    ReDim Preserve m_Bad(0 To ((m_BadCount * 2) - 1))
  End If
  m_Bad(m_BadCount) = Sector
  m_BadCount = (m_BadCount + 1)
End Sub

'Whether a match starting at Pos lies over a sector that could not be read.
Private Function OverBad(ByVal Pos As Currency) As Boolean
  Dim i As Long, s0 As Currency, s1 As Currency
  If m_BadCount = 0 Then Exit Function
  s0 = Int(Pos / m_SS)
  s1 = Int((Pos + (FindLength - 1)) / m_SS)
  For i = 0 To (m_BadCount - 1)
    If (m_Bad(i) >= s0) And (m_Bad(i) <= s1) Then
      OverBad = True
      Exit Function
    End If
  Next i
End Function
