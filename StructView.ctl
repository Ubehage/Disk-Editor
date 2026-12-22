VERSION 5.00
Begin VB.UserControl StructView
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   ScaleHeight     =   3600
   ScaleWidth      =   4500
   Begin DiskEditor.ScrollBar sbV
      Height          =   3000
      Left            =   4200
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   5292
   End
End
Attribute VB_Name = "StructView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'The Structure panel (WORKPLAN, "The window", and T1.4): the name of the structure under the cursor and
'where it lies, a separator, then one row per field: its offset in the sector, its name and its value. A
'value that does not fit beside the name goes on a line of its own. A check shows "OK" in green, a failed
'one what is wrong in red. The current field (the one under the hex view's cursor) has the
'COLOR_BUTTON_HOVER band and the 7 px green square. A click on a field raises FieldClick, a double click
'FieldDblClick. The sign Chr$(187) marks a field a double click jumps from (a partition's start).
'Needs ScrollBar.ctl, modStruct.bas (STRUCT_INFO), modDraw.bas, modMouse.bas, IMouseClient.cls and the
'palette (modMain.bas). The scroll bar is written "DiskEditor.ScrollBar" above.

Implements IMouseClient

Public Event FieldClick(ByVal Index As Long)
Public Event FieldDblClick(ByVal Index As Long)

Private Const ROW_HEIGHT As Long = 15      'pixels
Private Const BAR_SIZE As Long = 17
Private Const LEFT_MARGIN As Long = 14     'the green square sits left of it
Private Const RIGHT_MARGIN As Long = 4
Private Const WHEEL_LINES As Long = 3

Private Type SV_LINE
  Field As Long            '-1 = the title, the where-line or the separator
  LeftText As String
  LeftColor As Long
  RightText As String
  RightColor As Long
  CheckText As String      'drawn after RightText
  CheckColor As Long
  IsSeparator As Boolean
End Type

Private Declare Function SV_GetDoubleClickTime Lib "user32" Alias "GetDoubleClickTime" () As Long
Private Declare Function SV_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long

Dim m_Buffer As DRAW_BUFFER
Dim m_HiddenText As String   'what Refresh last gave as the hidden window text
Dim m_RowsText As String     'the rows part of it, made again only after MakeLines (m_RowsMade = False)
Dim m_RowsMade As Boolean
Dim m_MouseModule As Boolean
Dim m_Font As StdFont
Dim m_Info As STRUCT_INFO
Dim m_HasInfo As Boolean
Dim m_Current As Long          'the current field, -1 = none
Dim m_Lines() As SV_LINE
Dim m_LineCount As Long
Dim m_LinesFor As Long         'the width in characters m_Lines was made for (-1 = to be made)
Dim m_Top As Long
Dim m_Updating As Boolean
Dim m_LastClickField As Long
Dim m_LastClickTime As Long

'The layout in pixels (Layout).
Dim m_W As Long
Dim m_H As Long
Dim m_CW As Long
Dim m_TextDY As Long
Dim m_ListRight As Long
Dim m_VisLines As Long
Dim m_Cols As Long             'characters that fit on a line

'--- What is shown ---

'PanelInfo (modStruct): a structure (FieldCount > 0), or only its Title and Where as a message. (A Friend
'method with the structure as its argument cannot be called through the control's extender.)
Public Sub ShowInfo()
  m_Info = PanelInfo
  m_HasInfo = True
  m_Current = -1
  m_Top = 0
  m_LinesFor = -1
  Refresh
End Sub

Public Sub Clear()
  m_HasInfo = False
  m_Current = -1
  m_Top = 0
  m_LineCount = 0
  m_LinesFor = -1
  Refresh
End Sub

'The field under the hex view's cursor (-1 = none); scrolled into view.
Public Property Let Current(ByVal Index As Long)
  If Index = m_Current Then Exit Property
  m_Current = Index
  Layout
  EnsureVisible
  Refresh
End Property

Public Property Get Current() As Long
  Current = m_Current
End Property

Public Sub Wheel(ByVal Notches As Double)
  Dim n As Long
  n = CLng(Int((Notches * WHEEL_LINES) + 0.5))
  If (n = 0) And (Notches <> 0) Then n = Sgn(Notches)
  Layout
  SetTop (m_Top - n)
  Refresh
End Sub

'--- Lines ---

Private Sub AddLine(ByVal Field As Long, ByVal LeftText As String, ByVal LeftColor As Long, ByVal RightText As String, ByVal RightColor As Long)
  If m_LineCount > UBound(m_Lines) Then ReDim Preserve m_Lines(0 To ((m_LineCount * 2) + 15))
  With m_Lines(m_LineCount)
    .Field = Field
    .LeftText = LeftText
    .LeftColor = LeftColor
    .RightText = RightText
    .RightColor = RightColor
    .CheckText = ""
    .CheckColor = COLOR_TEXT
    .IsSeparator = False
  End With
  m_LineCount = (m_LineCount + 1)
End Sub

'Text broken at spaces into lines of at most Cols columns (Cols characters, fewer of a wider one such as CJK).
Private Sub AddWrapped(ByVal Text As String, ByVal Color As Long, ByVal Cols As Long)
  Dim p As Long, n As Long
  Do While TextCols(Text) > Cols
    n = FitCols(Text, Cols)
    p = InStrRev(Text, " ", (n + 1))
    If p < 2 Then p = (n + 1)
    AddLine -1, RTrim$(Left$(Text, (p - 1))), Color, "", COLOR_TEXT
    Text = LTrim$(Mid$(Text, p))
  Loop
  If Len(Text) > 0 Then AddLine -1, Text, Color, "", COLOR_TEXT
End Sub

Private Function CutText(ByVal Text As String, ByVal Cols As Long) As String
  If Cols < 4 Then Cols = 4
  If TextCols(Text) > Cols Then CutText = (Left$(Text, FitCols(Text, (Cols - 3))) & "...") Else CutText = Text
End Function

'Columns (the width of "0") Text takes: Len(Text), more with characters drawn wider (CJK, WORKPLAN T1.12).
Private Function TextCols(Text As String) As Long
  TextCols = DrawTextCols(Text, m_Font)
End Function

'How many characters at the start of Text fit in Cols columns (at least one, so a line always takes some).
Private Function FitCols(Text As String, ByVal Cols As Long) As Long
  FitCols = DrawTextFit(Text, m_Font, ((Cols * m_CW) * Screen.TwipsPerPixelX))
  If FitCols < 1 Then FitCols = 1
End Function

'The lines for the width (characters) there is: one per field, two or three when its value does not fit.
Private Sub MakeLines(ByVal Cols As Long)
  Dim i As Long, lt As String, v As String, c As String, cc As Long, whole As Long
  m_LineCount = 0
  ReDim m_Lines(0 To 31)
  m_LinesFor = Cols
  m_RowsMade = False
  If m_HasInfo = False Then Exit Sub
  If Cols < 10 Then Cols = 10
  AddWrapped m_Info.Title, COLOR_TEXT, Cols
  AddWrapped m_Info.Where, COLOR_TEXT_DISABLED, Cols
  If m_Info.FieldCount = 0 Then Exit Sub
  AddLine -1, "", COLOR_TEXT, "", COLOR_TEXT
  m_Lines(m_LineCount - 1).IsSeparator = True
  For i = 0 To (m_Info.FieldCount - 1)
    With m_Info.Fields(i)
      'Offset -1: a row without a place in a sector (the cluster map, WORKPLAN T1.7).
      If .Offset >= 0 Then lt = (Right$(("00" & Hex$(.Offset)), 3) & " " & .Name) Else lt = .Name
      If .JumpPos >= 0 Then lt = (lt & " " & Chr$(187))
      v = .Value
      c = .CheckText
      If .Check = CHECK_OK Then cc = COLOR_GREEN Else cc = COLOR_RED
      whole = TextCols(v)
      If Len(c) > 0 Then whole = ((whole + 1) + TextCols(c))
      If whole = 0 Then
        'No value and no check (a cluster map's part title): the label alone, no empty line under it
        '(seen in run r33-17: with the list's scroll bar the title no longer had room for the gap before a value).
        AddLine i, CutText(lt, Cols), COLOR_TEXT_DISABLED, "", COLOR_TEXT
      ElseIf ((TextCols(lt) + 2) + whole) <= Cols Then
        AddLine i, lt, COLOR_TEXT_DISABLED, v, COLOR_TEXT
        m_Lines(m_LineCount - 1).CheckText = c
        m_Lines(m_LineCount - 1).CheckColor = cc
      Else
        'The value on a line of its own has the whole width (a GUID's 36 characters fit).
        AddLine i, CutText(lt, Cols), COLOR_TEXT_DISABLED, "", COLOR_TEXT
        If (whole <= Cols) Or (Len(c) = 0) Then
          AddLine i, "", COLOR_TEXT, CutText(v, IIf(Len(c) > 0, ((Cols - 1) - TextCols(c)), Cols)), COLOR_TEXT
          m_Lines(m_LineCount - 1).CheckText = c
          m_Lines(m_LineCount - 1).CheckColor = cc
        Else
          AddLine i, "", COLOR_TEXT, CutText(v, Cols), COLOR_TEXT
          AddLine i, "", COLOR_TEXT, "", COLOR_TEXT
          m_Lines(m_LineCount - 1).CheckText = CutText(c, Cols)
          m_Lines(m_LineCount - 1).CheckColor = cc
        End If
      End If
    End With
  Next i
End Sub

'--- Layout ---

Private Function MaxTop() As Long
  MaxTop = (m_LineCount - m_VisLines)
  If MaxTop < 0 Then MaxTop = 0
End Function

Private Sub SetTop(ByVal LineNo As Long)
  If LineNo > MaxTop() Then LineNo = MaxTop()
  If LineNo < 0 Then LineNo = 0
  m_Top = LineNo
End Sub

Private Sub EnsureVisible()
  Dim i As Long, first As Long, last As Long
  If m_Current < 0 Then Exit Sub
  first = -1
  For i = 0 To (m_LineCount - 1)
    If m_Lines(i).Field = m_Current Then
      If first < 0 Then first = i
      last = i
    End If
  Next i
  If first < 0 Then Exit Sub
  If first < m_Top Then
    SetTop first
  ElseIf last >= (m_Top + m_VisLines) Then
    SetTop ((last - m_VisLines) + 1)
  End If
End Sub

'Twice: the scroll bar, once shown, leaves fewer characters a line.
Private Sub Layout()
  Dim pX As Long, pY As Long, showBar As Boolean, k As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  m_W = (UserControl.ScaleWidth \ pX)
  m_H = (UserControl.ScaleHeight \ pY)
  m_CW = (DrawTextWidth("0", m_Font) \ pX)
  If m_CW < 1 Then m_CW = 7
  m_TextDY = ((ROW_HEIGHT - (DrawTextHeight(m_Font) \ pY)) \ 2)
  If m_TextDY < 0 Then m_TextDY = 0
  m_VisLines = (m_H \ ROW_HEIGHT)
  If m_VisLines < 1 Then m_VisLines = 1
  For k = 1 To 2
    If showBar Then m_ListRight = (m_W - BAR_SIZE) Else m_ListRight = m_W
    m_Cols = (((m_ListRight - LEFT_MARGIN) - RIGHT_MARGIN) \ m_CW)
    If m_Cols <> m_LinesFor Then MakeLines m_Cols
    showBar = (m_LineCount > m_VisLines)
    If showBar = False Then Exit For
    If m_ListRight <> m_W Then Exit For
  Next k
  If m_Top > MaxTop() Then m_Top = MaxTop()
  If UserControl.Ambient.UserMode = False Then Exit Sub
  m_Updating = True
  If showBar Then
    If (sbV.Left <> (m_ListRight * pX)) Or (sbV.Height <> (m_H * pY)) Then sbV.Move (m_ListRight * pX), 0, (BAR_SIZE * pX), (m_H * pY)
    sbV.Max = MaxTop()
    sbV.LargeChange = m_VisLines
    sbV.SmallChange = 1
    sbV.Value = m_Top
  End If
  If sbV.Visible <> showBar Then sbV.Visible = showBar
  m_Updating = False
End Sub

Private Sub sbV_Change()
  If m_Updating Then Exit Sub
  SetTop sbV.Value
  Refresh
End Sub

Private Sub sbV_Scroll()
  If m_Updating Then Exit Sub
  SetTop sbV.Value
  Refresh
End Sub

'--- Drawing ---

Public Sub Refresh()
  Dim i As Long, ln As Long, y As Long
  If DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) = False Then Exit Sub
  Layout
  DrawClear m_Buffer, COLOR_BACKGROUND
  For i = 0 To m_VisLines
    ln = (m_Top + i)
    If ln >= m_LineCount Then Exit For
    y = (i * ROW_HEIGHT)
    If y >= m_H Then Exit For
    DrawLineAt ln, y
  Next i
  DrawPresent m_Buffer
  ShowState
End Sub

'What the list shows, as its hidden window text (modWindow.SetHiddenText): a first line with the scroll state,
'then one line per row: its number, its field (-1: title, where-line, separator), the left text, the value and
'the check, separated by tabs. Tests in the VM find a field's row in it and click where the row is (owner,
'2026-12-21: tests must not act blindly).
Private Sub ShowState()
  Dim t As String, i As Long
  t = ("Structure list: top line " & CStr(m_Top) & " of " & CStr(m_LineCount) & ", " & CStr(m_VisLines) & " lines on screen, " & CStr(ROW_HEIGHT) & " px a line, current field " & CStr(m_Current))
  If m_RowsMade = False Then
    m_RowsText = ""
    For i = 0 To (m_LineCount - 1)
      With m_Lines(i)
        m_RowsText = (m_RowsText & vbLf & CStr(i) & vbTab & CStr(.Field) & vbTab & .LeftText & vbTab & .RightText & vbTab & .CheckText)
      End With
    Next i
    m_RowsMade = True
  End If
  t = (t & m_RowsText)
  If t = m_HiddenText Then Exit Sub
  m_HiddenText = t
  SetHiddenText UserControl.hWnd, t
End Sub

Private Sub FillPx(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  If (X2 < X1) Or (Y2 < Y1) Then Exit Sub
  DrawFill m_Buffer, (X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY), (X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY), Color
End Sub

Private Sub TextPx(ByVal X As Long, ByVal Y As Long, Text As String, ByVal Color As Long)
  DrawText m_Buffer, (X * Screen.TwipsPerPixelX), (Y * Screen.TwipsPerPixelY), Text, m_Font, Color
End Sub

Private Sub DrawLineAt(ByVal LineNo As Long, ByVal Y As Long)
  Dim xr As Long, w As Long, ty As Long, isFirst As Boolean
  With m_Lines(LineNo)
    ty = (Y + m_TextDY)
    If .IsSeparator Then
      FillPx 0, (Y + (ROW_HEIGHT \ 2)), (m_ListRight - 1), (Y + (ROW_HEIGHT \ 2)), COLOR_OUTLINE
      Exit Sub
    End If
    If (.Field >= 0) And (.Field = m_Current) Then
      FillPx 0, Y, (m_ListRight - 1), ((Y + ROW_HEIGHT) - 1), COLOR_BUTTON_HOVER
      isFirst = True
      If LineNo > 0 Then isFirst = (m_Lines(LineNo - 1).Field <> .Field)
      If isFirst Then FillPx 4, (Y + 4), 10, (Y + 10), COLOR_GREEN
    End If
    If .Field >= 0 Then
      If Len(.LeftText) > 0 Then TextPx LEFT_MARGIN, ty, .LeftText, .LeftColor
      xr = (m_ListRight - RIGHT_MARGIN)
      If Len(.CheckText) > 0 Then
        w = (DrawTextWidth(.CheckText, m_Font) \ Screen.TwipsPerPixelX)
        TextPx (xr - w), ty, .CheckText, .CheckColor
        xr = ((xr - w) - m_CW)
      End If
      If Len(.RightText) > 0 Then TextPx (xr - (DrawTextWidth(.RightText, m_Font) \ Screen.TwipsPerPixelX)), ty, .RightText, .RightColor
    Else
      TextPx (LEFT_MARGIN - 10), ty, .LeftText, .LeftColor
    End If
  End With
End Sub

'--- The mouse ---

Private Function FieldAt(ByVal X As Long, ByVal Y As Long) As Long
  Dim ln As Long
  FieldAt = -1
  If (Y < 0) Or (X >= m_ListRight) Then Exit Function
  ln = (m_Top + (Y \ ROW_HEIGHT))
  If (ln < 0) Or (ln >= m_LineCount) Then Exit Function
  FieldAt = m_Lines(ln).Field
End Function

Private Sub HandleDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  Dim f As Long, t As Long
  If MouseButton <> mcbLeft Then Exit Sub
  Layout
  f = FieldAt(X, Y)
  If f < 0 Then Exit Sub
  t = SV_GetTickCount()
  If (f = m_LastClickField) And ((t - m_LastClickTime) <= SV_GetDoubleClickTime()) Then
    m_LastClickField = -1
    RaiseEvent FieldDblClick(f)
  Else
    m_LastClickField = f
    m_LastClickTime = t
    RaiseEvent FieldClick(f)
  End If
End Sub

Private Sub IMouseClient_MouseEnter()
End Sub

Private Sub IMouseClient_MouseExit()
End Sub

Private Sub IMouseClient_MouseMove(ByVal X As Long, ByVal Y As Long)
End Sub

Private Sub IMouseClient_MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  HandleDown MouseButton, X, Y
End Sub

Private Sub IMouseClient_MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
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

'--- The control ---

Public Property Get hWnd() As Long
  hWnd = UserControl.hWnd
End Property

Private Sub UserControl_Initialize()
  Set m_Font = New StdFont
  m_Font.Name = FONT_SECONDARY
  m_Font.Size = FONTSIZE_SECONDARY
  m_Current = -1
  m_LinesFor = -1
  m_LastClickField = -1
  ReDim m_Lines(0 To 31)
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  RegisterMouse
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
  If m_MouseModule = True Then MouseUnregister UserControl.hWnd
  DrawFree m_Buffer
End Sub
