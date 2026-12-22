VERSION 5.00
Begin VB.UserControl HexView
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   3600
   ScaleWidth      =   4800
   Begin VB.Timer tmrTrack
      Enabled         =   0   'False
      Interval        =   50
      Left            =   0
      Top             =   0
   End
   Begin DiskEditor.ScrollBar sbV
      Height          =   3000
      Left            =   4500
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   5292
   End
End
Attribute VB_Name = "HexView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'The hex and text view of a source (WORKPLAN T1.2 and "The window"; Design.md, section 5). Owner-drawn,
'built as ../EasyCopy/ListView.ctl.
'  - Each sector is a boundary line ("Sector N", and what the program adds through GetSectorLabel) and
'    SectorSize / 16 rows: the offset (12 hex digits), 16 bytes in hex, the same bytes as text (ANSI, a dot
'    for what cannot be shown). Offsets and zero bytes are dimmed. A sector that could not be read shows
'    "??" and its Windows error in red.
'  - Positions are bytes, as Currency (64 bits). The scroll bar's value is a Long: when the lines do not
'    fit in BAR_RANGE, the bar stands for a position, and its arrows and track still move one line and one
'    page (sbV_Change).
'  - Reads only the sectors on screen, through a cache of CACHE_BLOCKS blocks of 64 KB.
'  - A cursor in the hex or the text part (Tab switches), a selection (Shift, or the mouse dragged), the
'    bytes of a field (SetField) on a lighter band.
'  - Editing (WORKPLAN T3.1): while Editable (Write mode), frmMain passes typed characters to TypeChar; they
'    change the cursor byte in the DiskReader's memory (nothing is written here). Changed bytes, and the
'    boundary line of a changed sector, are yellow. In the hex part a box round the low digit means the high
'    one was typed and the low one is next.
'Needs ScrollBar.ctl, DiskReader.cls, modDraw.bas, modMouse.bas, IMouseClient.cls, NumText and the palette
'(modMain.bas). The scroll bar is written "DiskEditor.ScrollBar" above.

Implements IMouseClient

Public Event CursorMoved()
Public Event GetSectorLabel(ByVal Sector As Currency, Text As String)   'Text starts as "Sector N"
Public Event KeyDown(KeyCode As Integer, Shift As Integer)              'the keys the view does not use
Public Event ContextMenu()                                              'the right mouse button was released over a byte (T1.9)
Public Event Changed(ByVal Pos As Currency, ByVal Length As Long)       'a typed byte changed (T3.1)
Public Event EditMessage(ByVal Text As String)                          'why a typed byte was not changed

Private Const ROW_HEIGHT As Long = 15      'pixels
Private Const HEADER_HEIGHT As Long = 18
Private Const BAR_SIZE As Long = 17
Private Const LEFT_MARGIN As Long = 6
Private Const BYTES_PER_ROW As Long = 16
Private Const COL_HEX As Long = 14         'columns in characters from the left margin
Private Const COL_TEXT As Long = 64
Private Const BAR_RANGE As Long = 1000000000
Private Const WHEEL_LINES As Long = 3
Private Const CACHE_BLOCKS As Long = 4
Private Const BLOCK_BYTES As Long = 65536
Private Const ERROR_HANDLE_EOF As Long = 38
Private Const VK_SHIFT As Long = &H10

Private Type HV_POINT
  X As Long
  Y As Long
End Type

Private Type CACHE_BLOCK
  FirstSector As Currency   '-1 = empty
  Count As Long             'sectors read
  Data() As Byte
  Errors() As Long
  Used As Long              'the least recently used block is replaced
End Type

Private Declare Function HV_GetCursorPos Lib "user32" Alias "GetCursorPos" (lpPoint As HV_POINT) As Long
Private Declare Function HV_ScreenToClient Lib "user32" Alias "ScreenToClient" (ByVal hWnd As Long, lpPoint As HV_POINT) As Long
Private Declare Function HV_GetKeyState Lib "user32" Alias "GetKeyState" (ByVal nVirtKey As Long) As Integer

Dim m_Buffer As DRAW_BUFFER
Dim m_HiddenText As String   'what Refresh last gave as the hidden window text
Dim m_MouseModule As Boolean
Dim m_Font As StdFont
Dim m_Reader As DiskReader
Dim m_HexText(0 To 255) As String
Dim m_CharText(0 To 255) As String

Dim m_SectorSize As Long
Dim m_SectorCount As Currency
Dim m_End As Currency          'the bytes shown: 0 to m_End - 1
Dim m_LinesPerSector As Long   'the boundary line and the rows
Dim m_Lines As Currency
Dim m_Top As Currency          'the first line on screen
Dim m_Cursor As Currency       'a byte
Dim m_Anchor As Currency       'the other end of the selection (= m_Cursor: nothing selected)
Dim m_InText As Boolean        'the cursor is in the text part
Dim m_FieldStart As Currency
Dim m_FieldLength As Long
Dim m_HasFocus As Boolean
Dim m_Dragging As Boolean
Dim m_RightDown As Boolean     'the right button went down over a byte (T1.9)
Dim m_Updating As Boolean      'Layout is setting the scroll bar: its events are ignored
Dim m_BarScaled As Boolean
Dim m_BarLarge As Long
Dim m_BarLast As Long          'the bar's value as Layout set it
Dim m_Editable As Boolean      'Write mode: typing changes bytes (T3.1)
Dim m_LowNext As Boolean       'the high hex digit of the cursor byte was typed; the low one is next

Dim m_Cache(0 To (CACHE_BLOCKS - 1)) As CACHE_BLOCK
Dim m_UseCount As Long
Dim m_BlockSectors As Long

Dim m_TabStops As Collection   'the controls whose TabStop is off while the view has the focus

'The layout in pixels (Layout).
Dim m_W As Long
Dim m_H As Long
Dim m_CW As Long               'the width of one character
Dim m_TextDY As Long
Dim m_ListTop As Long
Dim m_ListBottom As Long
Dim m_ListRight As Long
Dim m_VisLines As Long         'whole lines that fit

'--- The source ---

'Shows a source from its start: an open DiskReader, or Nothing (or a closed one) for an empty view.
Public Sub SetSource(Reader As DiskReader)
  Dim i As Long, lastSector As Currency, rest As Currency
  Set m_Reader = Reader
  For i = 0 To (CACHE_BLOCKS - 1)
    m_Cache(i).FirstSector = -1
    m_Cache(i).Count = 0
    m_Cache(i).Used = 0
  Next i
  m_Top = 0
  m_Cursor = 0
  m_Anchor = 0
  m_LowNext = False
  m_FieldLength = 0
  m_Lines = 0
  m_SectorSize = 0
  m_SectorCount = 0
  m_End = 0
  If Not (m_Reader Is Nothing) Then
    If m_Reader.IsOpen Then
      m_SectorSize = m_Reader.SectorSize
      m_SectorCount = m_Reader.SectorCount
      m_End = (m_SectorCount * m_SectorSize)
      If m_Reader.Size < m_End Then m_End = m_Reader.Size
    End If
  End If
  If (m_SectorSize > 0) And (m_End > 0) Then
    m_LinesPerSector = (1 + (m_SectorSize \ BYTES_PER_ROW))
    m_BlockSectors = (BLOCK_BYTES \ m_SectorSize)
    If m_BlockSectors < 1 Then m_BlockSectors = 1
    lastSector = (m_SectorCount - 1)
    rest = (m_End - (lastSector * m_SectorSize))
    m_Lines = (((lastSector * m_LinesPerSector) + 1) + DivFloor((rest + (BYTES_PER_ROW - 1)), BYTES_PER_ROW))
  Else
    m_End = 0
  End If
  Refresh
  RaiseEvent CursorMoved
End Sub

Public Property Get HasSource() As Boolean
  HasSource = (m_End > 0)
End Property

Public Property Get CursorPos() As Currency
  CursorPos = m_Cursor
End Property

Public Property Get CursorSector() As Currency
  If m_SectorSize > 0 Then CursorSector = DivFloor(m_Cursor, m_SectorSize)
End Property

Public Property Get InText() As Boolean
  InText = m_InText
End Property

'The selection: at least the byte under the cursor.
Public Property Get SelStart() As Currency
  If m_Anchor < m_Cursor Then SelStart = m_Anchor Else SelStart = m_Cursor
End Property

Public Property Get SelLength() As Currency
  SelLength = (Abs(m_Cursor - m_Anchor) + 1)
End Property

'Moves the cursor to a byte (kept inside the source), and shows it.
Public Sub MoveTo(ByVal Pos As Currency, Optional ByVal Extend As Boolean = False)
  If m_End = 0 Then Exit Sub
  SetCursor Pos, Extend
End Sub

'Moves the cursor to a byte (kept inside the source) and scrolls so that ViewFrom's line is the second on
'screen: the first is then its sector's boundary line when ViewFrom starts a sector. For Go to and the
'sector buttons (WORKPLAN T1.3). ViewFrom -1 = Pos.
Public Sub ShowAt(ByVal Pos As Currency, Optional ByVal ViewFrom As Currency = -1)
  If m_End = 0 Then Exit Sub
  If Pos > (m_End - 1) Then Pos = (m_End - 1)
  If Pos < 0 Then Pos = 0
  If (ViewFrom < 0) Or (ViewFrom > (m_End - 1)) Then ViewFrom = Pos
  m_Cursor = Pos
  m_Anchor = Pos
  m_LowNext = False
  Layout
  SetTop (LineOf(ViewFrom) - 1)
  EnsureVisible
  Refresh
  RaiseEvent CursorMoved
End Sub

'The number of bytes shown: the source's size.
Public Property Get Length() As Currency
  Length = m_End
End Property

'The bytes of the field under the cursor get a lighter band (Length 0: none).
Public Sub SetField(ByVal Start As Currency, ByVal Length As Long)
  m_FieldStart = Start
  m_FieldLength = Length
  Refresh
End Sub

'The mouse wheel: Notches as modWindow gives them (positive = away from the user = towards the start).
Public Sub Wheel(ByVal Notches As Double)
  Dim n As Currency
  If m_End = 0 Then Exit Sub
  n = CCur(Int((Notches * WHEEL_LINES) + 0.5))
  If (n = 0) And (Notches <> 0) Then n = Sgn(Notches)
  Layout
  SetTop (m_Top - n)
  Refresh
End Sub

'--- Editing (WORKPLAN T3.1) ---

'Write mode: typed characters change bytes. Off: they are refused with a message.
Public Property Get Editable() As Boolean
  Editable = m_Editable
End Property

Public Property Let Editable(ByVal New_Editable As Boolean)
  m_Editable = New_Editable
  m_LowNext = False
  Refresh
End Property

'Reads what is shown again (after the bytes changed in memory or were written), and shows it.
Public Sub Reload()
  Dim i As Long
  For i = 0 To (CACHE_BLOCKS - 1)
    m_Cache(i).FirstSector = -1
    m_Cache(i).Count = 0
    m_Cache(i).Used = 0
  Next i
  Refresh
End Sub

'A typed character (frmMain passes KeyPress here while the view has the focus). In the hex part a hex digit
'sets the cursor byte's high digit, then its low one, and the cursor moves on; other characters do nothing.
'In the text part the character's byte (ANSI) becomes the cursor byte, and the cursor moves on. A selection
'ends at the cursor. Returns True when the key was the view's (also when it was refused).
Public Function TypeChar(ByVal KeyAscii As Integer) As Boolean
  Dim d As Long, v As Long, b() As Byte, errText As String, byteDone As Boolean
  If (m_End = 0) Or (KeyAscii < 32) Or (KeyAscii = 127) Then Exit Function
  TypeChar = True
  If Not m_Editable Then
    RaiseEvent EditMessage("Read-only: tick ""Write mode"" to change bytes.")
    Exit Function
  End If
  If m_InText Then
    v = (KeyAscii And &HFF)
    byteDone = True
  Else
    d = HexDigit(KeyAscii)
    If d < 0 Then Exit Function
    v = ByteValue(m_Cursor)
    If v < 0 Then v = 0
    If m_LowNext Then
      v = ((v And &HF0) Or d)
      byteDone = True
    Else
      v = ((d * 16) Or (v And &HF))
    End If
  End If
  ReDim b(0 To 0)
  b(0) = CByte(v)
  m_Anchor = m_Cursor
  If Not m_Reader.ChangeBytes(m_Cursor, b, errText) Then
    m_LowNext = False
    Refresh
    RaiseEvent EditMessage(errText)
    Exit Function
  End If
  Reload
  RaiseEvent Changed(m_Cursor, 1)
  If byteDone Then
    m_LowNext = False
    If m_Cursor < (m_End - 1) Then
      SetCursor (m_Cursor + 1), False
    Else
      Refresh
      RaiseEvent CursorMoved
    End If
  Else
    m_LowNext = True
    Refresh
    RaiseEvent CursorMoved
  End If
End Function

Private Function HexDigit(ByVal KeyAscii As Integer) As Long
  Select Case KeyAscii
    Case 48 To 57: HexDigit = (KeyAscii - 48)
    Case 65 To 70: HexDigit = (KeyAscii - 55)
    Case 97 To 102: HexDigit = (KeyAscii - 87)
    Case Else: HexDigit = -1
  End Select
End Function

'A byte as shown (changes included), -1 when its sector cannot be read.
Private Function ByteValue(ByVal Pos As Currency) As Long
  Dim s As Currency, b As Long, idx As Long
  s = DivFloor(Pos, m_SectorSize)
  b = GetBlock(s)
  idx = CLng(s - m_Cache(b).FirstSector)
  If (idx < 0) Or (idx >= m_Cache(b).Count) Then
    ByteValue = -1
  ElseIf m_Cache(b).Errors(idx) <> 0 Then
    ByteValue = -1
  Else
    ByteValue = m_Cache(b).Data((idx * m_SectorSize) + CLng(Pos - (s * m_SectorSize)))
  End If
End Function

'--- Positions ---

'Int(Value / Divisor), exact for every Currency value (a Double rounds the quotient).
Private Function DivFloor(ByVal Value As Currency, ByVal Divisor As Long) As Currency
  Dim q As Currency
  q = Int(CDbl(Value) / CDbl(Divisor))
  If (q * Divisor) > Value Then q = (q - 1)
  If ((q + 1) * Divisor) <= Value Then q = (q + 1)
  DivFloor = q
End Function

'The line that shows a byte.
Private Function LineOf(ByVal Pos As Currency) As Currency
  Dim s As Currency
  s = DivFloor(Pos, m_SectorSize)
  LineOf = (((s * m_LinesPerSector) + 1) + DivFloor((Pos - (s * m_SectorSize)), BYTES_PER_ROW))
End Function

'The sector of a line, and its row in that sector (-1 = the boundary line).
Private Sub LineParts(ByVal LineNo As Currency, Sector As Currency, Row As Long)
  Sector = DivFloor(LineNo, m_LinesPerSector)
  Row = (CLng(LineNo - (Sector * m_LinesPerSector)) - 1)
End Sub

Private Function RowStart(ByVal Pos As Currency) As Currency
  RowStart = (DivFloor(Pos, BYTES_PER_ROW) * BYTES_PER_ROW)
End Function

Private Function MaxTop() As Currency
  MaxTop = (m_Lines - m_VisLines)
  If MaxTop < 0 Then MaxTop = 0
End Function

Private Sub SetTop(ByVal LineNo As Currency)
  If LineNo > MaxTop() Then LineNo = MaxTop()
  If LineNo < 0 Then LineNo = 0
  m_Top = LineNo
End Sub

'Scrolls so that the cursor's line is on screen; above, with its sector's boundary line when it is the
'sector's first row.
Private Sub EnsureVisible()
  Dim ln As Currency, s As Currency, r As Long
  Layout
  ln = LineOf(m_Cursor)
  If ln < m_Top Then
    LineParts ln, s, r
    If r = 0 Then SetTop (ln - 1) Else SetTop ln
  ElseIf ln >= (m_Top + m_VisLines) Then
    SetTop ((ln - m_VisLines) + 1)
  End If
End Sub

Private Sub SetCursor(ByVal Pos As Currency, ByVal Extend As Boolean)
  If Pos > (m_End - 1) Then Pos = (m_End - 1)
  If Pos < 0 Then Pos = 0
  m_Cursor = Pos
  If Extend = False Then m_Anchor = Pos
  m_LowNext = False
  EnsureVisible
  Refresh
  RaiseEvent CursorMoved
End Sub

'--- The scroll bar ---

'The bar's value for m_Top. Scaled, the top maps to LargeChange .. BAR_RANGE - LargeChange, so that a step
'of an arrow (1) or of the track (LargeChange) is never cut at the bar's ends and sbV_Change can tell them.
Private Function BarValue() As Long
  Dim mt As Currency
  mt = MaxTop()
  If m_BarScaled = False Then
    BarValue = CLng(m_Top)
  ElseIf m_Top >= mt Then
    BarValue = (BAR_RANGE - m_BarLarge)
  Else
    BarValue = (m_BarLarge + CLng(Int((CDbl(m_Top) / CDbl(mt)) * CDbl(BAR_RANGE - (2 * m_BarLarge)))))
  End If
End Function

Private Function TopFromBar(ByVal Value As Long) As Currency
  Dim mt As Currency
  mt = MaxTop()
  If m_BarScaled = False Then
    TopFromBar = Value
  ElseIf Value <= m_BarLarge Then
    TopFromBar = 0
  ElseIf Value >= (BAR_RANGE - m_BarLarge) Then
    TopFromBar = mt
  Else
    TopFromBar = CCur(Int((CDbl(Value - m_BarLarge) / CDbl(BAR_RANGE - (2 * m_BarLarge))) * CDbl(mt)))
  End If
End Function

Private Sub sbV_Change()
  Dim v As Long, d As Long
  If m_Updating Then Exit Sub
  v = sbV.Value
  d = (v - m_BarLast)
  If m_BarScaled = False Then
    SetTop v
  ElseIf d = 0 Then
    Exit Sub
  ElseIf Abs(d) = 1 Then
    SetTop (m_Top + d)
  ElseIf Abs(d) = m_BarLarge Then
    SetTop (m_Top + (Sgn(d) * m_VisLines))
  Else
    SetTop TopFromBar(v)
  End If
  Refresh
End Sub

'While the thumb is dragged: the position it stands for.
Private Sub sbV_Scroll()
  If m_Updating Then Exit Sub
  SetTop TopFromBar(sbV.Value)
  Refresh
End Sub

'--- Layout ---

Private Sub Layout()
  Dim pX As Long, pY As Long, mt As Currency, showBar As Boolean
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  m_W = (UserControl.ScaleWidth \ pX)
  m_H = (UserControl.ScaleHeight \ pY)
  m_CW = (DrawTextWidth("0", m_Font) \ pX)
  If m_CW < 1 Then m_CW = 7
  m_TextDY = ((ROW_HEIGHT - (DrawTextHeight(m_Font) \ pY)) \ 2)
  If m_TextDY < 0 Then m_TextDY = 0
  m_ListTop = HEADER_HEIGHT
  m_ListBottom = m_H
  m_ListRight = (m_W - BAR_SIZE)
  m_VisLines = ((m_ListBottom - m_ListTop) \ ROW_HEIGHT)
  If m_VisLines < 1 Then m_VisLines = 1
  mt = MaxTop()
  If m_Top > mt Then m_Top = mt
  If m_Top < 0 Then m_Top = 0
  If UserControl.Ambient.UserMode = False Then Exit Sub
  showBar = (m_Lines > m_VisLines)
  m_Updating = True
  If showBar Then
    MoveBar m_ListRight, 0, BAR_SIZE, m_H
    m_BarScaled = (mt > BAR_RANGE)
    If m_BarScaled Then
      m_BarLarge = CLng((CDbl(m_VisLines) * CDbl(BAR_RANGE)) / CDbl(mt))
      If m_BarLarge < 2 Then m_BarLarge = 2
      sbV.Max = BAR_RANGE
      sbV.LargeChange = m_BarLarge
    Else
      sbV.Max = CLng(mt)
      sbV.LargeChange = m_VisLines
    End If
    sbV.SmallChange = 1
    m_BarLast = BarValue()
    sbV.Value = m_BarLast
  End If
  If sbV.Visible <> showBar Then sbV.Visible = showBar
  m_Updating = False
End Sub

Private Sub MoveBar(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
  Dim pX As Long, pY As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  If (sbV.Left <> (X * pX)) Or (sbV.Top <> (Y * pY)) Or (sbV.Width <> (W * pX)) Or (sbV.Height <> (H * pY)) Then
    sbV.Move (X * pX), (Y * pY), (W * pX), (H * pY)
  End If
End Sub

Private Function HexX(ByVal i As Long) As Long
  If i >= 8 Then HexX = (LEFT_MARGIN + (m_CW * ((COL_HEX + (i * 3)) + 1))) Else HexX = (LEFT_MARGIN + (m_CW * (COL_HEX + (i * 3))))
End Function

Private Function TextX(ByVal i As Long) As Long
  TextX = (LEFT_MARGIN + (m_CW * (COL_TEXT + i)))
End Function

'--- Drawing ---

Public Sub Refresh()
  If DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) = False Then Exit Sub
  Layout
  DrawClear m_Buffer, COLOR_BACKGROUND
  If m_End > 0 Then
    DrawHeader
    DrawLines
  End If
  DrawPresent m_Buffer
  ShowState
End Sub

'What the view shows, as its hidden window text (modWindow.SetHiddenText): tests in the VM read the scroll
'position from it, which the status line does not give (owner, 2026-12-21: tests must not act blindly).
Private Sub ShowState()
  Dim t As String, s As Currency, r As Long, s2 As Currency, e As Long, errs As String, ln As Currency
  If m_End = 0 Then
    t = "Hex view: empty"
  Else
    LineParts m_Top, s, r
    If r < 0 Then r = 0
    t = ("Hex view: top line " & CStr(m_Top) & " of " & CStr(m_Lines) & ", first byte 0x" & HexText((s * m_SectorSize) + (r * BYTES_PER_ROW)) & ", " & CStr(m_VisLines) & " lines on screen, cursor in the " & IIf(m_InText, "text", "hex") & " part")
    'The read errors of the sectors on screen, as their boundary lines show them.
    ln = ((m_Top + m_VisLines) - 1)
    If ln > (m_Lines - 1) Then ln = (m_Lines - 1)
    LineParts ln, s2, r
    Do While s <= s2
      e = SectorError(s)
      If (e <> 0) And (e <> ERROR_HANDLE_EOF) Then errs = (errs & IIf(Len(errs) > 0, ", ", "") & CStr(s) & " (" & CStr(e) & ")")
      s = (s + 1)
    Loop
    If Len(errs) > 0 Then t = (t & ", read errors in sectors " & errs)
    If m_Editable Then t = (t & ", write mode")
    If Not (m_Reader Is Nothing) Then
      If m_Reader.ChangedSectors > 0 Then t = (t & ", " & CStr(m_Reader.ChangedSectors) & " sectors changed, " & CStr(m_Reader.ChangedBytes) & " bytes")
    End If
    If m_LowNext Then t = (t & ", low digit next")
  End If
  If t = m_HiddenText Then Exit Sub
  m_HiddenText = t
  SetHiddenText UserControl.hWnd, t
End Sub

'A filled rectangle in pixels, inclusive.
Private Sub FillPx(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  If (X2 < X1) Or (Y2 < Y1) Then Exit Sub
  DrawFill m_Buffer, (X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY), (X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY), Color
End Sub

Private Sub BoxPx(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  DrawFrame m_Buffer, (X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY), (X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY), Color
End Sub

Private Sub TextPx(ByVal X As Long, ByVal Y As Long, Text As String, ByVal Color As Long)
  DrawText m_Buffer, (X * Screen.TwipsPerPixelX), (Y * Screen.TwipsPerPixelY), Text, m_Font, Color
End Sub

Private Sub DrawHeader()
  Dim i As Long, y As Long
  y = (((HEADER_HEIGHT - 1) - ROW_HEIGHT) \ 2)
  TextPx LEFT_MARGIN, (y + m_TextDY), "Offset", COLOR_TEXT_DISABLED
  For i = 0 To (BYTES_PER_ROW - 1)
    TextPx HexX(i), (y + m_TextDY), m_HexText(i), COLOR_TEXT_DISABLED
  Next i
  TextPx TextX(0), (y + m_TextDY), "0123456789ABCDEF", COLOR_TEXT_DISABLED
  FillPx 0, (HEADER_HEIGHT - 1), (m_ListRight - 1), (HEADER_HEIGHT - 1), COLOR_OUTLINE
End Sub

Private Sub DrawLines()
  Dim i As Long, ln As Currency, s As Currency, r As Long, y As Long
  For i = 0 To m_VisLines
    ln = (m_Top + i)
    If ln >= m_Lines Then Exit For
    y = (m_ListTop + (i * ROW_HEIGHT))
    If y >= m_ListBottom Then Exit For
    LineParts ln, s, r
    If r < 0 Then DrawBoundary s, y Else DrawRow s, r, y
  Next i
End Sub

'The line before a sector: "Sector N", what the program adds, and a read error.
Private Sub DrawBoundary(ByVal Sector As Currency, ByVal Y As Long)
  Dim t As String, e As Long, x2 As Long, tx As Long, tw As Long, yMid As Long, c As Long
  t = ("Sector " & NumText(Sector))
  RaiseEvent GetSectorLabel(Sector, t)
  e = SectorError(Sector)
  c = COLOR_TEXT_DISABLED
  If Not (m_Reader Is Nothing) Then
    If m_Reader.EditIndex(Sector) >= 0 Then
      t = (t & " " & Chr$(183) & " changed")
      c = COLOR_YELLOW
    End If
  End If
  If e <> 0 Then
    t = (t & " " & Chr$(183) & " read error " & CStr(e))
    c = COLOR_RED
  End If
  x2 = (TextX(BYTES_PER_ROW) - 1)
  yMid = (Y + (ROW_HEIGHT \ 2))
  FillPx LEFT_MARGIN, yMid, x2, yMid, COLOR_OUTLINE_LIGHT
  tw = (DrawTextWidth(t, m_Font) \ Screen.TwipsPerPixelX)
  tx = ((x2 - (2 * m_CW)) - tw)
  If tx < (LEFT_MARGIN + 6) Then tx = (LEFT_MARGIN + 6)
  FillPx (tx - 6), Y, ((tx + tw) + 5), ((Y + ROW_HEIGHT) - 1), COLOR_BACKGROUND
  TextPx tx, (Y + m_TextDY), t, c
End Sub

Private Sub DrawRow(ByVal Sector As Currency, ByVal Row As Long, ByVal Y As Long)
  Dim pos As Currency, p As Currency, b As Long, k As Long, i As Long, n As Long, v As Long, e As Long
  Dim fore As Long, back As Long, ty As Long, y2 As Long, idx As Long, selA As Currency, selB As Currency
  Dim hasSel As Boolean, ed As Long
  pos = ((Sector * m_SectorSize) + (Row * BYTES_PER_ROW))
  ed = -1
  If Not (m_Reader Is Nothing) Then ed = m_Reader.EditIndex(Sector)
  n = BYTES_PER_ROW
  If (pos + n) > m_End Then n = CLng(m_End - pos)
  b = GetBlock(Sector)
  idx = CLng(Sector - m_Cache(b).FirstSector)
  If (idx < 0) Or (idx >= m_Cache(b).Count) Then
    e = ERROR_HANDLE_EOF
  Else
    e = m_Cache(b).Errors(idx)
    k = ((idx * m_SectorSize) + (Row * BYTES_PER_ROW))
  End If
  hasSel = (m_Anchor <> m_Cursor)
  If m_Anchor < m_Cursor Then
    selA = m_Anchor
    selB = m_Cursor
  Else
    selA = m_Cursor
    selB = m_Anchor
  End If
  ty = (Y + m_TextDY)
  y2 = ((Y + ROW_HEIGHT) - 1)
  TextPx LEFT_MARGIN, ty, OffsetText(pos), COLOR_TEXT_DISABLED
  For i = 0 To (n - 1)
    p = (pos + i)
    back = -1
    If hasSel And (p >= selA) And (p <= selB) Then
      back = COLOR_GREEN_DISABLED
    ElseIf (m_FieldLength > 0) And (p >= m_FieldStart) And (p < (m_FieldStart + m_FieldLength)) Then
      back = COLOR_BUTTON_HOVER
    End If
    If back <> -1 Then
      FillPx (HexX(i) - (m_CW \ 2)), Y, (((HexX(i) + (2 * m_CW)) + (m_CW - (m_CW \ 2))) - 1), y2, back
      FillPx TextX(i), Y, ((TextX(i) + m_CW) - 1), y2, back
    End If
    If e <> 0 Then
      TextPx HexX(i), ty, "??", COLOR_RED
      TextPx TextX(i), ty, "?", COLOR_RED
    Else
      v = m_Cache(b).Data(k + i)
      If ed >= 0 Then
        If m_Reader.ByteChanged(ed, ((Row * BYTES_PER_ROW) + i)) Then v = (v Or &H100)
      End If
      If v >= &H100 Then
        fore = COLOR_YELLOW
        v = (v And &HFF)
      ElseIf back = COLOR_GREEN_DISABLED Then
        fore = COLOR_TEXT_ONGREEN
      ElseIf v = 0 Then
        fore = COLOR_TEXT_DISABLED
      Else
        fore = COLOR_TEXT
      End If
      TextPx HexX(i), ty, m_HexText(v), fore
      TextPx TextX(i), ty, m_CharText(v), fore
    End If
  Next i
  'The cursor: a green box in the part it is in, a dimmer one in the other part.
  If (m_Cursor >= pos) And (m_Cursor < (pos + n)) Then
    i = CLng(m_Cursor - pos)
    If m_HasFocus Then fore = COLOR_GREEN Else fore = COLOR_GREEN_DISABLED
    If m_InText Then back = COLOR_GREEN_DISABLED Else back = fore
    If m_LowNext And (Not m_InText) Then
      BoxPx ((HexX(i) + m_CW) - 1), Y, ((HexX(i) + (2 * m_CW)) + 1), y2, back
    Else
      BoxPx (HexX(i) - 2), Y, ((HexX(i) + (2 * m_CW)) + 1), y2, back
    End If
    If m_InText Then back = fore Else back = COLOR_GREEN_DISABLED
    BoxPx (TextX(i) - 1), Y, (TextX(i) + m_CW), y2, back
  End If
End Sub

'12 hex digits (more past 256 TiB).
Private Function OffsetText(ByVal Pos As Currency) As String
  Dim hi As Currency, lo As Long, s As String
  hi = DivFloor(Pos, 16777216)
  lo = CLng(Pos - (hi * 16777216))
  s = Hex$(hi)
  If Len(s) < 6 Then s = (String$((6 - Len(s)), "0") & s)
  OffsetText = (s & Right$(("00000" & Hex$(lo)), 6))
End Function

'--- Reading (only what is on screen) ---

'The cache block that holds a sector, read when needed.
Private Function GetBlock(ByVal Sector As Currency) As Long
  Dim i As Long, firstSec As Currency, oldest As Long
  firstSec = (DivFloor(Sector, m_BlockSectors) * m_BlockSectors)
  If m_UseCount >= 2000000000 Then
    For i = 0 To (CACHE_BLOCKS - 1)
      m_Cache(i).Used = 0
    Next i
    m_UseCount = 0
  End If
  m_UseCount = (m_UseCount + 1)
  For i = 0 To (CACHE_BLOCKS - 1)
    If (m_Cache(i).FirstSector = firstSec) And (m_Cache(i).Count > 0) Then
      m_Cache(i).Used = m_UseCount
      GetBlock = i
      Exit Function
    End If
  Next i
  oldest = 0
  For i = 1 To (CACHE_BLOCKS - 1)
    If m_Cache(i).Used < m_Cache(oldest).Used Then oldest = i
  Next i
  m_Cache(oldest).FirstSector = firstSec
  m_Cache(oldest).Count = 0
  m_Cache(oldest).Used = m_UseCount
  If Not (m_Reader Is Nothing) Then m_Cache(oldest).Count = m_Reader.ReadSectors(firstSec, m_BlockSectors, m_Cache(oldest).Data, m_Cache(oldest).Errors)
  GetBlock = oldest
End Function

'0, or the Windows error of a sector that could not be read.
Private Function SectorError(ByVal Sector As Currency) As Long
  Dim b As Long, idx As Long
  b = GetBlock(Sector)
  idx = CLng(Sector - m_Cache(b).FirstSector)
  If (idx < 0) Or (idx >= m_Cache(b).Count) Then
    SectorError = ERROR_HANDLE_EOF
  Else
    SectorError = m_Cache(b).Errors(idx)
  End If
End Function

'--- The mouse ---

'The byte at a point (pixels; above or below the rows counts as the first or last row on screen) and the
'part it is in. False when nothing is shown.
Private Function ByteAt(ByVal X As Long, ByVal Y As Long, Pos As Currency, IsText As Boolean) As Boolean
  Dim ln As Currency, s As Currency, r As Long, col As Long, rel As Long
  If m_End = 0 Then Exit Function
  If Y < m_ListTop Then Y = m_ListTop
  If Y > ((m_ListTop + (m_VisLines * ROW_HEIGHT)) - 1) Then Y = ((m_ListTop + (m_VisLines * ROW_HEIGHT)) - 1)
  ln = (m_Top + ((Y - m_ListTop) \ ROW_HEIGHT))
  If ln > (m_Lines - 1) Then ln = (m_Lines - 1)
  LineParts ln, s, r
  If r < 0 Then r = 0
  IsText = (X >= (TextX(0) - m_CW))
  If IsText Then
    col = ((X - TextX(0)) \ m_CW)
  Else
    rel = ((X - HexX(0)) + (m_CW \ 2))
    If rel < 0 Then rel = 0
    If rel >= (24 * m_CW) Then rel = (rel - m_CW)
    col = (rel \ (3 * m_CW))
  End If
  If col < 0 Then col = 0
  If col > (BYTES_PER_ROW - 1) Then col = (BYTES_PER_ROW - 1)
  Pos = (((s * m_SectorSize) + (r * BYTES_PER_ROW)) + col)
  If Pos > (m_End - 1) Then Pos = (m_End - 1)
  ByteAt = True
End Function

Private Function KeyIsDown(ByVal VirtKey As Long) As Boolean
  KeyIsDown = ((HV_GetKeyState(VirtKey) And &H8000) <> 0)
End Function

Private Sub TakeFocus()
  On Error Resume Next
  UserControl.SetFocus
  On Error GoTo 0
End Sub

Private Sub HandleDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  Dim p As Currency, t As Boolean
  TakeFocus
  m_RightDown = False
  If (MouseButton = mcbRight) And (m_End > 0) Then
    'The right button (WORKPLAN T1.9): a byte outside the selection is selected alone, a byte inside it keeps
    'it; either way the part clicked is the active one. Its release raises ContextMenu.
    Layout
    If (Y < m_ListTop) Or (X >= m_ListRight) Then Exit Sub
    If ByteAt(X, Y, p, t) Then
      m_InText = t
      m_RightDown = True
      If (p < SelStart) Or (p >= (SelStart + SelLength)) Then
        SetCursor p, False
      Else
        Refresh
        RaiseEvent CursorMoved
      End If
    End If
    Exit Sub
  End If
  If (MouseButton <> mcbLeft) Or (m_End = 0) Then Exit Sub
  Layout
  If (Y < m_ListTop) Or (X >= m_ListRight) Then Exit Sub
  If ByteAt(X, Y, p, t) Then
    m_InText = t
    m_Dragging = True
    SetCursor p, KeyIsDown(VK_SHIFT)
    tmrTrack.Enabled = True
  End If
End Sub

Private Sub HandleMove(ByVal X As Long, ByVal Y As Long)
  Dim p As Currency, t As Boolean
  If m_Dragging = False Then Exit Sub
  If ByteAt(X, Y, p, t) Then
    If p <> m_Cursor Then SetCursor p, True
  End If
End Sub

Private Sub HandleUp()
  m_Dragging = False
  tmrTrack.Enabled = False
End Sub

'While a selection is dragged above or below the rows, the view scrolls a line at a time.
Private Sub tmrTrack_Timer()
  Dim pt As HV_POINT, p As Currency, t As Boolean
  If m_Dragging = False Then
    tmrTrack.Enabled = False
    Exit Sub
  End If
  Call HV_GetCursorPos(pt)
  Call HV_ScreenToClient(UserControl.hWnd, pt)
  Layout
  If pt.Y < m_ListTop Then
    SetTop (m_Top - 1)
  ElseIf pt.Y >= (m_ListTop + (m_VisLines * ROW_HEIGHT)) Then
    SetTop (m_Top + 1)
  Else
    Exit Sub
  End If
  If ByteAt(pt.X, pt.Y, p, t) Then SetCursor p, True
End Sub

Private Sub IMouseClient_MouseEnter()
End Sub

Private Sub IMouseClient_MouseExit()
End Sub

Private Sub IMouseClient_MouseMove(ByVal X As Long, ByVal Y As Long)
  HandleMove X, Y
End Sub

Private Sub IMouseClient_MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  HandleDown MouseButton, X, Y
End Sub

Private Sub IMouseClient_MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  If MouseButton = mcbRight Then
    If m_RightDown Then
      m_RightDown = False
      RaiseEvent ContextMenu
    End If
    Exit Sub
  End If
  HandleUp
End Sub

Private Sub IMouseClient_Click()
End Sub

Private Sub RegisterMouse()
  If m_MouseModule = True Then Exit Sub
  If UserControl.Ambient.UserMode = False Then Exit Sub
  m_MouseModule = MouseRegister(UserControl.hWnd, Me)
End Sub

'--- Own mouse handling, used when modMouse is not available (IDE) ---

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Or (Button <> vbLeftButton) Then Exit Sub
  HandleDown mcbLeft, (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Then Exit Sub
  HandleMove (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Or (Button <> vbLeftButton) Then Exit Sub
  HandleUp
End Sub

'--- The keyboard ---

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
End Sub

'The scroll bar takes the focus when it is shown: it passes every key here first and never uses one itself.
Private Sub sbV_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
  KeyCode = 0
End Sub

Private Sub HandleKey(KeyCode As Integer, Shift As Integer)
  Dim p As Currency, extendSel As Boolean, ctrlDown As Boolean, rows As Long
  If KeyCode = 0 Then Exit Sub
  If m_End = 0 Then
    RaiseEvent KeyDown(KeyCode, Shift)
    Exit Sub
  End If
  extendSel = ((Shift And vbShiftMask) <> 0)
  ctrlDown = ((Shift And vbCtrlMask) <> 0)
  Layout
  p = m_Cursor
  rows = (m_VisLines - 2)
  If rows < 1 Then rows = 1
  Select Case KeyCode
    Case vbKeyLeft: p = (p - 1)
    Case vbKeyRight: p = (p + 1)
    Case vbKeyUp: p = (p - BYTES_PER_ROW)
    Case vbKeyDown: p = (p + BYTES_PER_ROW)
    Case vbKeyPageUp
      p = (p - (rows * BYTES_PER_ROW))
      SetTop (m_Top - rows)
    Case vbKeyPageDown
      p = (p + (rows * BYTES_PER_ROW))
      SetTop (m_Top + rows)
    Case vbKeyHome
      If ctrlDown Then p = 0 Else p = RowStart(p)
    Case vbKeyEnd
      If ctrlDown Then p = (m_End - 1) Else p = (RowStart(p) + (BYTES_PER_ROW - 1))
    Case vbKeyTab
      KeyCode = 0
      m_InText = (Not m_InText)
      m_LowNext = False
      Refresh
      RaiseEvent CursorMoved
      Exit Sub
    Case Else
      RaiseEvent KeyDown(KeyCode, Shift)
      Exit Sub
  End Select
  KeyCode = 0
  SetCursor p, extendSel
End Sub

'Tab switches between the hex and the text part (WORKPLAN T1.2). VB gives the Tab key to a control only
'when no other control on the form can take the focus, so while the view has the focus, the other
'controls' TabStop is off; it comes back when the focus leaves (by the mouse).
Private Sub HoldTabStops(ByVal Hold As Boolean)
  Dim c As Object, i As Long, ts As Boolean, selfName As String
  On Error Resume Next
  If Hold Then
    If Not (m_TabStops Is Nothing) Then Exit Sub
    Set m_TabStops = New Collection
    selfName = UserControl.Extender.Name
    For Each c In UserControl.Parent.Controls
      ts = False
      ts = c.TabStop
      If Err.Number <> 0 Then ts = False
      Err.Clear
      If ts And (c.Name <> selfName) Then
        m_TabStops.Add c
        c.TabStop = False
      End If
      Err.Clear
    Next c
  Else
    If m_TabStops Is Nothing Then Exit Sub
    For i = 1 To m_TabStops.Count
      m_TabStops(i).TabStop = True
    Next i
    Set m_TabStops = Nothing
  End If
  Err.Clear
  On Error GoTo 0
End Sub

'--- The control ---

Public Property Get hWnd() As Long
  hWnd = UserControl.hWnd
End Property

Private Sub UserControl_Initialize()
  Dim i As Long
  Set m_Font = New StdFont
  m_Font.Name = FONT_SECONDARY
  m_Font.Size = FONTSIZE_SECONDARY
  For i = 0 To 255
    m_HexText(i) = Right$(("0" & Hex$(i)), 2)
    If ((i >= 32) And (i < 127)) Or (i >= 160) Then m_CharText(i) = Chr$(i) Else m_CharText(i) = "."
  Next i
  For i = 0 To (CACHE_BLOCKS - 1)
    m_Cache(i).FirstSector = -1
  Next i
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  RegisterMouse
End Sub

Private Sub UserControl_EnterFocus()
  m_HasFocus = True
  HoldTabStops True
  Refresh
End Sub

Private Sub UserControl_ExitFocus()
  m_HasFocus = False
  HoldTabStops False
  Refresh
End Sub

Private Sub UserControl_Resize()
  Refresh
End Sub

Private Sub UserControl_Show()
  Refresh
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) Then
    DrawPresent m_Buffer
  Else
    Refresh
  End If
End Sub

Private Sub UserControl_Terminate()
  tmrTrack.Enabled = False
  If m_MouseModule = True Then MouseUnregister UserControl.hWnd
  DrawFree m_Buffer
End Sub
