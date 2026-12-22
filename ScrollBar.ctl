VERSION 5.00
Begin VB.UserControl ScrollBar
   AutoRedraw      =   0   'False
   BackColor       =   &H002A2A2A&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   255
   ScaleHeight     =   3600
   ScaleWidth      =   255
   Begin VB.Timer tmrRepeat
      Enabled         =   0   'False
      Interval        =   350
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "ScrollBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'An owner-drawn scroll bar (EasyCopy3 T1.1; Design.md, section 5), vertical or horizontal:
'  - arrows (a step), the track beside the thumb (a page), the thumb (dragged);
'  - a held arrow or track repeats after REPEAT_DELAY ms, every REPEAT_RATE ms; the track repeats only
'    until the thumb reaches the cursor, an arrow only while the cursor is on it;
'  - keyboard when it has the focus: arrow keys, Page Up/Down, Home, End; each key is first raised as
'    KeyDown, so a control that contains the bar can take the keys (ListView.ctl does);
'  - the mouse wheel through Wheel, called by the parent (Windows gives the wheel to the focused window
'    and its parents, not to the control under the cursor).
'Min, Max, Value, SmallChange and LargeChange are Long (VB's own scroll bar stops at 32,767).
'Events as VB's: Scroll while the thumb is dragged; Change when the user has changed the value (at the end
'of a drag too) and when code has, except while ChangedByCode is True (as the other controls).
'Needs modDraw.bas, modMouse.bas, IMouseClient.cls and the palette constants (modMain.bas).

Implements IMouseClient

Public Enum ScrollBar_Orientation
  sbVertical = 0
  sbHorizontal = 1
End Enum

Private Const PART_NONE As Long = 0
Private Const PART_ARROW_DEC As Long = 1
Private Const PART_TRACK_DEC As Long = 2
Private Const PART_THUMB As Long = 3
Private Const PART_TRACK_INC As Long = 4
Private Const PART_ARROW_INC As Long = 5

Private Const MIN_THUMB As Long = 12       'pixels
Private Const REPEAT_DELAY As Long = 350   'ms before a held arrow or track repeats
Private Const REPEAT_RATE As Long = 50     'ms between repeats
Private Const WHEEL_STEPS As Long = 3      'SmallChange steps per notch of the wheel
Private Const DRAG_POLL As Long = 30       'ms between cursor reads while the thumb is dragged

Private Type SB_POINT
  X As Long
  Y As Long
End Type

Private Declare Function SB_GetCursorPos Lib "user32" Alias "GetCursorPos" (lpPoint As SB_POINT) As Long
Private Declare Function SB_ScreenToClient Lib "user32" Alias "ScreenToClient" (ByVal hWnd As Long, lpPoint As SB_POINT) As Long

Private Const PROPNAME_ORIENTATION As String = "Orientation"
Private Const PROPNAME_MIN As String = "Min"
Private Const PROPNAME_MAX As String = "Max"
Private Const PROPNAME_VALUE As String = "Value"
Private Const PROPNAME_SMALL As String = "SmallChange"
Private Const PROPNAME_LARGE As String = "LargeChange"
Private Const PROPNAME_ENABLED As String = "Enabled"

Dim m_Orientation As ScrollBar_Orientation
Dim m_Min As Long
Dim m_Max As Long
Dim m_Value As Long
Dim m_Small As Long
Dim m_Large As Long
Dim m_Enabled As Boolean

Dim m_Buffer As DRAW_BUFFER
Dim m_HiddenText As String   'what Refresh last gave as the hidden window text
Dim m_MouseModule As Boolean   'modMouse handles the mouse (False in the IDE: the UserControl_Mouse* code does)
Dim m_Hot As Long              'the part under the cursor
Dim m_Pressed As Long          'the part held down, PART_NONE when none
Dim m_Cursor As Long           'the cursor along the bar, pixels
Dim m_CursorAcross As Long     'and across it
Dim m_DragOffset As Long       'pixels from the thumb's start to where it was grabbed
Dim m_DragStart As Long        'the value when the drag began

'The layout, in pixels along the bar (Layout).
Dim m_Len As Long
Dim m_Thick As Long
Dim m_Arrow As Long
Dim m_HasThumb As Boolean
Dim m_ThumbPos As Long
Dim m_ThumbLen As Long

Public Event Change()
Public Event Scroll()
Public Event KeyDown(KeyCode As Integer, Shift As Integer)   'before the bar uses a key; KeyCode = 0 keeps it from the bar

'--- Properties ---

Public Property Get Orientation() As ScrollBar_Orientation
  Orientation = m_Orientation
End Property
Public Property Get Min() As Long
  Min = m_Min
End Property
Public Property Get Max() As Long
  Max = m_Max
End Property
Public Property Get Value() As Long
  Value = m_Value
End Property
Public Property Get SmallChange() As Long
  SmallChange = m_Small
End Property
Public Property Get LargeChange() As Long
  LargeChange = m_Large
End Property
Public Property Get Enabled() As Boolean
  Enabled = m_Enabled
End Property

Public Property Let Orientation(ByVal New_Orientation As ScrollBar_Orientation)
  If m_Orientation = New_Orientation Then Exit Property
  m_Orientation = New_Orientation
  UserControl.PropertyChanged PROPNAME_ORIENTATION
  Refresh
End Property

Public Property Let Min(ByVal New_Min As Long)
  m_Min = New_Min
  If m_Max < m_Min Then m_Max = m_Min
  UserControl.PropertyChanged PROPNAME_MIN
  ClampAfterRangeChange
End Property

Public Property Let Max(ByVal New_Max As Long)
  m_Max = New_Max
  If m_Min > m_Max Then m_Min = m_Max
  UserControl.PropertyChanged PROPNAME_MAX
  ClampAfterRangeChange
End Property

Public Property Let Value(ByVal New_Value As Long)
  If ApplyValue(CDbl(New_Value)) Then
    UserControl.PropertyChanged PROPNAME_VALUE
    If ChangedByCode = False Then RaiseEvent Change
  End If
End Property

Public Property Let SmallChange(ByVal New_SmallChange As Long)
  If New_SmallChange < 1 Then New_SmallChange = 1
  m_Small = New_SmallChange
  UserControl.PropertyChanged PROPNAME_SMALL
End Property

Public Property Let LargeChange(ByVal New_LargeChange As Long)
  If New_LargeChange < 1 Then New_LargeChange = 1
  m_Large = New_LargeChange
  UserControl.PropertyChanged PROPNAME_LARGE
  Refresh
End Property

Public Property Let Enabled(ByVal New_Enabled As Boolean)
  If m_Enabled = New_Enabled Then Exit Property
  m_Enabled = New_Enabled
  UserControl.PropertyChanged PROPNAME_ENABLED
  If m_Enabled = False Then
    tmrRepeat.Enabled = False
    m_Pressed = PART_NONE
    m_Hot = PART_NONE
  End If
  Refresh
End Property

'The mouse wheel: Notches as modWindow gives them (positive = away from the user = towards Min).
Public Sub Wheel(ByVal Notches As Double)
  If (m_Enabled = False) Or (m_Max <= m_Min) Then Exit Sub
  If ApplyValue(CDbl(m_Value) - (Notches * WHEEL_STEPS * m_Small)) Then RaiseEvent Change
End Sub

'A new range keeps the value inside it (as VB's scroll bar, which then raises Change).
Private Sub ClampAfterRangeChange()
  Dim v As Long
  v = m_Value
  If v < m_Min Then v = m_Min
  If v > m_Max Then v = m_Max
  If v <> m_Value Then
    m_Value = v
    UserControl.PropertyChanged PROPNAME_VALUE
    Refresh
    If ChangedByCode = False Then RaiseEvent Change
  Else
    Refresh
  End If
End Sub

'Sets the value, kept inside Min..Max, and redraws. Raises nothing. True when it changed.
Private Function ApplyValue(ByVal NewValue As Double) As Boolean
  Dim v As Long
  If NewValue < m_Min Then NewValue = m_Min
  If NewValue > m_Max Then NewValue = m_Max
  v = CLng(NewValue)
  If v = m_Value Then Exit Function
  m_Value = v
  Refresh
  ApplyValue = True
End Function

'--- Layout and drawing ---

Private Sub Layout()
  Dim track As Long, range As Double
  If m_Orientation = sbVertical Then
    m_Len = (UserControl.ScaleHeight \ Screen.TwipsPerPixelY)
    m_Thick = (UserControl.ScaleWidth \ Screen.TwipsPerPixelX)
  Else
    m_Len = (UserControl.ScaleWidth \ Screen.TwipsPerPixelX)
    m_Thick = (UserControl.ScaleHeight \ Screen.TwipsPerPixelY)
  End If
  m_Arrow = m_Thick
  If (m_Arrow * 2) > m_Len Then m_Arrow = (m_Len \ 2)
  track = (m_Len - (m_Arrow * 2))
  range = (CDbl(m_Max) - CDbl(m_Min))
  m_HasThumb = False
  If m_Enabled And (range > 0) And (track > 0) Then
    m_ThumbLen = CLng((track * CDbl(m_Large)) / (range + m_Large))
    If m_ThumbLen < MIN_THUMB Then m_ThumbLen = MIN_THUMB
    If m_ThumbLen < track Then
      m_HasThumb = True
      m_ThumbPos = (m_Arrow + CLng((track - m_ThumbLen) * ((CDbl(m_Value) - m_Min) / range)))
    End If
  End If
End Sub

Public Sub Refresh()
  Dim c As Long
  If DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_CONTROLS) = False Then Exit Sub
  Layout
  DrawClear m_Buffer, COLOR_CONTROLS
  If m_HasThumb Then
    'A held track is darker on the side being paged.
    If m_Pressed = PART_TRACK_DEC Then FillAlong m_Arrow, (m_ThumbPos - 1), 0, COLOR_BACKGROUND
    If m_Pressed = PART_TRACK_INC Then FillAlong (m_ThumbPos + m_ThumbLen), ((m_Len - m_Arrow) - 1), 0, COLOR_BACKGROUND
    If m_Pressed = PART_THUMB Then
      c = COLOR_TEXT_DISABLED
    ElseIf m_Hot = PART_THUMB Then
      c = COLOR_OUTLINE_LIGHT
    Else
      c = COLOR_BACKGROUND_DISABLED
    End If
    FillAlong m_ThumbPos, ((m_ThumbPos + m_ThumbLen) - 1), 3, c
  End If
  DrawArrow PART_ARROW_DEC
  DrawArrow PART_ARROW_INC
  DrawFrame m_Buffer, 0, 0, (UserControl.ScaleWidth - Screen.TwipsPerPixelX), (UserControl.ScaleHeight - Screen.TwipsPerPixelY), COLOR_OUTLINE
  DrawPresent m_Buffer
  ShowState
End Sub

'Its value and where its parts are, as its hidden window text (modWindow.SetHiddenText): tests in the VM take
'the thumb's place from it instead of assuming it (owner, 2026-12-21: tests must not act blindly).
Private Sub ShowState()
  Dim t As String
  t = ("Scroll bar: value " & CStr(m_Value) & " of " & CStr(m_Min) & " to " & CStr(m_Max) & ", arrows " & CStr(m_Arrow) & " px, ")
  If m_HasThumb Then t = (t & "thumb " & CStr(m_ThumbPos) & " to " & CStr((m_ThumbPos + m_ThumbLen) - 1) & " px") Else t = (t & "no thumb")
  If t = m_HiddenText Then Exit Sub
  m_HiddenText = t
  SetHiddenText UserControl.hWnd, t
End Sub

'Fills from A1 to A2 along the bar (pixels, inclusive), Inset pixels in from both long edges.
Private Sub FillAlong(ByVal A1 As Long, ByVal A2 As Long, ByVal Inset As Long, ByVal Color As Long)
  Dim pX As Long, pY As Long
  If A2 < A1 Then Exit Sub
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  If m_Orientation = sbVertical Then
    DrawFill m_Buffer, (pX * Inset), (pY * A1), (pX * ((m_Thick - 1) - Inset)), (pY * A2), Color
  Else
    DrawFill m_Buffer, (pX * A1), (pY * Inset), (pX * A2), (pY * ((m_Thick - 1) - Inset)), Color
  End If
End Sub

Private Sub DrawArrow(ByVal Part As Long)
  Dim a1 As Long, a2 As Long, back As Long, fore As Long, s As Long, i As Long, a As Long, m As Long
  Dim pX As Long, pY As Long
  If m_Arrow < 1 Then Exit Sub
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  If Part = PART_ARROW_DEC Then
    a1 = 0
    a2 = (m_Arrow - 1)
  Else
    a1 = (m_Len - m_Arrow)
    a2 = (m_Len - 1)
  End If
  If m_HasThumb = False Then
    back = COLOR_CONTROLS
    fore = COLOR_BACKGROUND_DISABLED
  ElseIf m_Pressed = Part Then
    back = COLOR_BUTTON_PRESSED
    fore = COLOR_TEXT_HOVER
  ElseIf m_Hot = Part Then
    back = COLOR_BUTTON_HOVER
    fore = COLOR_TEXT_HOVER
  Else
    back = COLOR_CONTROLS
    fore = COLOR_OUTLINE_LIGHT
  End If
  FillAlong a1, a2, 0, back
  'The line between the arrow and the track.
  If Part = PART_ARROW_DEC Then FillAlong a2, a2, 0, COLOR_OUTLINE Else FillAlong a1, a1, 0, COLOR_OUTLINE
  'A triangle pointing away from the track: rows 1, 3, 5... pixels wide.
  s = (m_Thick \ 4)
  If s < 2 Then s = 2
  m = ((m_Thick - 1) \ 2)
  For i = 0 To (s - 1)
    If Part = PART_ARROW_DEC Then
      a = ((((a1 + a2) \ 2) - (s \ 2)) + i)
    Else
      a = ((((a1 + a2) \ 2) + (s \ 2)) - i)
    End If
    If m_Orientation = sbVertical Then
      DrawFill m_Buffer, (pX * (m - i)), (pY * a), (pX * (m + i)), (pY * a), fore
    Else
      DrawFill m_Buffer, (pX * a), (pY * (m - i)), (pX * a), (pY * (m + i)), fore
    End If
  Next
End Sub

'--- The mouse ---

Private Function HitTest(ByVal Along As Long) As Long
  If Along < m_Arrow Then
    HitTest = PART_ARROW_DEC
  ElseIf Along >= (m_Len - m_Arrow) Then
    HitTest = PART_ARROW_INC
  ElseIf m_HasThumb = False Then
    HitTest = PART_NONE
  ElseIf Along < m_ThumbPos Then
    HitTest = PART_TRACK_DEC
  ElseIf Along < (m_ThumbPos + m_ThumbLen) Then
    HitTest = PART_THUMB
  Else
    HitTest = PART_TRACK_INC
  End If
End Function

Private Function AlongOf(ByVal X As Long, ByVal Y As Long) As Long
  If m_Orientation = sbVertical Then AlongOf = Y Else AlongOf = X
End Function

'One step of a part: an arrow is SmallChange, the track LargeChange.
Private Sub DoPart(ByVal Part As Long)
  Dim d As Double
  Select Case Part
    Case PART_ARROW_DEC: d = -m_Small
    Case PART_ARROW_INC: d = m_Small
    Case PART_TRACK_DEC: d = -m_Large
    Case PART_TRACK_INC: d = m_Large
    Case Else: Exit Sub
  End Select
  If ApplyValue(CDbl(m_Value) + d) Then RaiseEvent Change
End Sub

'The cursor, read directly: while a part is held, modMouse reports moves only where the control is
'visible, but a dragged thumb follows the cursor anywhere, as Windows' scroll bar does.
Private Sub ReadCursor()
  Dim p As SB_POINT
  Call SB_GetCursorPos(p)
  Call SB_ScreenToClient(UserControl.hWnd, p)
  SetCursor p.X, p.Y
End Sub

Private Sub SetCursor(ByVal X As Long, ByVal Y As Long)
  m_Cursor = AlongOf(X, Y)
  If m_Orientation = sbVertical Then m_CursorAcross = X Else m_CursorAcross = Y
End Sub

'The part under the cursor; PART_NONE when the cursor is beside the bar.
Private Function CursorPart() As Long
  If (m_CursorAcross < 0) Or (m_CursorAcross >= m_Thick) Or (m_Cursor < 0) Or (m_Cursor >= m_Len) Then
    CursorPart = PART_NONE
  Else
    CursorPart = HitTest(m_Cursor)
  End If
End Function

Private Sub HandleDown(ByVal X As Long, ByVal Y As Long)
  Dim p As Long
  If m_Enabled = False Then Exit Sub
  Layout
  SetCursor X, Y
  p = HitTest(m_Cursor)
  If (p = PART_NONE) Or (m_HasThumb = False) Then Exit Sub
  m_Pressed = p
  m_Hot = p
  If p = PART_THUMB Then
    m_DragOffset = (m_Cursor - m_ThumbPos)
    m_DragStart = m_Value
    Refresh
    tmrRepeat.Interval = DRAG_POLL
    tmrRepeat.Enabled = True
  Else
    Refresh
    DoPart p
    tmrRepeat.Interval = REPEAT_DELAY
    tmrRepeat.Enabled = True
  End If
End Sub

'The thumb follows the cursor (m_Cursor).
Private Sub DragThumb()
  Dim track As Long, pos As Double
  Layout
  track = ((m_Len - (m_Arrow * 2)) - m_ThumbLen)
  If track <= 0 Then Exit Sub
  pos = ((m_Cursor - m_DragOffset) - m_Arrow)
  If ApplyValue(m_Min + ((pos / track) * (CDbl(m_Max) - CDbl(m_Min)))) Then RaiseEvent Scroll
End Sub

Private Sub HandleMove(ByVal X As Long, ByVal Y As Long)
  Dim h As Long
  SetCursor X, Y
  If m_Pressed = PART_THUMB Then
    DragThumb
    Exit Sub
  End If
  If m_Pressed <> PART_NONE Then Exit Sub
  Layout
  h = HitTest(m_Cursor)
  If h <> m_Hot Then
    m_Hot = h
    Refresh
  End If
End Sub

Private Sub HandleUp()
  Dim p As Long
  tmrRepeat.Enabled = False
  p = m_Pressed
  m_Pressed = PART_NONE
  Refresh
  If p = PART_THUMB Then
    If m_Value <> m_DragStart Then RaiseEvent Change
  End If
End Sub

'While a part is held: the thumb follows the cursor (every DRAG_POLL ms); an arrow or the track repeats
'(every REPEAT_RATE ms), but only while the cursor is on the arrow, or beyond the thumb on the paged side.
Private Sub tmrRepeat_Timer()
  If m_Pressed = PART_NONE Then
    tmrRepeat.Enabled = False
    Exit Sub
  End If
  ReadCursor
  If m_Pressed = PART_THUMB Then
    DragThumb
    Exit Sub
  End If
  If tmrRepeat.Interval <> REPEAT_RATE Then tmrRepeat.Interval = REPEAT_RATE
  Layout
  If CursorPart() = m_Pressed Then DoPart m_Pressed
End Sub

Private Sub IMouseClient_MouseEnter()
End Sub

Private Sub IMouseClient_MouseExit()
  If m_Hot = PART_NONE Then Exit Sub
  m_Hot = PART_NONE
  If m_Pressed = PART_NONE Then Refresh
End Sub

Private Sub IMouseClient_MouseMove(ByVal X As Long, ByVal Y As Long)
  HandleMove X, Y
End Sub

Private Sub IMouseClient_MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  If MouseButton <> mcbLeft Then Exit Sub
  HandleDown X, Y
End Sub

Private Sub IMouseClient_MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  If MouseButton <> mcbLeft Then Exit Sub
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
  HandleDown (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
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
  Dim v As Double
  If KeyCode = 0 Then Exit Sub
  RaiseEvent KeyDown(KeyCode, Shift)
  If KeyCode = 0 Then Exit Sub
  If (m_Enabled = False) Or (m_Max <= m_Min) Then Exit Sub
  v = m_Value
  Select Case KeyCode
    Case vbKeyUp, vbKeyLeft: v = (v - m_Small)
    Case vbKeyDown, vbKeyRight: v = (v + m_Small)
    Case vbKeyPageUp: v = (v - m_Large)
    Case vbKeyPageDown: v = (v + m_Large)
    Case vbKeyHome: v = m_Min
    Case vbKeyEnd: v = m_Max
    Case Else: Exit Sub
  End Select
  KeyCode = 0
  If ApplyValue(v) Then RaiseEvent Change
End Sub

'--- The control ---

Private Sub UserControl_InitProperties()
  m_Orientation = sbVertical
  m_Min = 0
  m_Max = 100
  m_Value = 0
  m_Small = 1
  m_Large = 10
  m_Enabled = True
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  m_Orientation = PropBag.ReadProperty(PROPNAME_ORIENTATION, sbVertical)
  m_Min = PropBag.ReadProperty(PROPNAME_MIN, 0)
  m_Max = PropBag.ReadProperty(PROPNAME_MAX, 100)
  m_Value = PropBag.ReadProperty(PROPNAME_VALUE, 0)
  m_Small = PropBag.ReadProperty(PROPNAME_SMALL, 1)
  m_Large = PropBag.ReadProperty(PROPNAME_LARGE, 10)
  m_Enabled = PropBag.ReadProperty(PROPNAME_ENABLED, True)
  RegisterMouse
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
  PropBag.WriteProperty PROPNAME_ORIENTATION, m_Orientation, sbVertical
  PropBag.WriteProperty PROPNAME_MIN, m_Min, 0
  PropBag.WriteProperty PROPNAME_MAX, m_Max, 100
  PropBag.WriteProperty PROPNAME_VALUE, m_Value, 0
  PropBag.WriteProperty PROPNAME_SMALL, m_Small, 1
  PropBag.WriteProperty PROPNAME_LARGE, m_Large, 10
  PropBag.WriteProperty PROPNAME_ENABLED, m_Enabled, True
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
  tmrRepeat.Enabled = False
  If m_MouseModule = True Then MouseUnregister UserControl.hWnd
  DrawFree m_Buffer
End Sub
