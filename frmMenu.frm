VERSION 5.00
Begin VB.Form frmMenu
   AutoRedraw      =   -1  'True
   BackColor       =   &H002A2A2A&
   BorderStyle     =   0  'None
   Caption         =   "DiskEditor menu"
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   ControlBox      =   0   'False
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   9
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00E0E0E0&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   2400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin VB.Timer WatchTimer
      Enabled         =   0   'False
      Interval        =   100
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "frmMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'A popup menu in the program's own look (Windows' popup menus cannot be given the dark colors without
'drawing every item anyway). Use: MenuClear, MenuAdd / MenuAddSeparator, MenuShow. The menu opens at the
'cursor and raises Chosen(Id) when the user picks an item; nothing is raised when it is closed without a
'choice (Escape, a click elsewhere, another program coming to the front).
'
'While the menu is open it holds the mouse capture. A click outside closes it and is then passed on to
'the window under the cursor, as with a Windows menu, except to the window set with KeepClickFrom.
'Keys: Up, Down, Enter, Escape.
'
'DiskEditor's copy (of StressMonitor's, which is CPU-Stress's with a VB.Timer) adds two things for the Open
'menu (WORKPLAN, "The window"): MenuAddHeading (a gray line that cannot be chosen) and a Tag per item, drawn
'in yellow at the right ("Windows").

Public Event Chosen(ByVal Id As Long)

Private Const SM_XVIRTUALSCREEN As Long = 76
Private Const SM_YVIRTUALSCREEN As Long = 77
Private Const SM_CXVIRTUALSCREEN As Long = 78
Private Const SM_CYVIRTUALSCREEN As Long = 79

Private Const ITEM_HEIGHT_PX As Long = 22
Private Const SEPARATOR_HEIGHT_PX As Long = 7
Private Const TEXT_LEFT_PX As Long = 24   'Room for the mark of the current item.
Private Const TEXT_RIGHT_PX As Long = 16
Private Const MIN_WIDTH_PX As Long = 120
Private Const EDGE_PX As Long = 3

Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal dwFlags As Long, ByVal dx As Long, ByVal dy As Long, ByVal cButtons As Long, ByVal dwExtraInfo As Long)

Private Const MOUSEEVENTF_LEFTDOWN As Long = &H2&

'Every item also has a hidden STATIC child window over its place, with its text (vbTab between columns): tests in
'the VM find an item by its text and click where it really is (owner, 2026-12-21: tests must not click blindly).
'Hidden windows are not drawn and get no mouse.
Private Const WS_CHILD As Long = &H40000000
Private Declare Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As Long, ByVal lpWindowName As Long, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Dim ItemWnds() As Long
Dim ItemWndCount As Long

Private Type MENU_ITEM
  Text As String
  Id As Long
  Checked As Boolean
  Separator As Boolean
  Heading As Boolean
  Tag As String
  Top As Long       'Twips, set by MenuShow.
  Height As Long
End Type

Dim Items() As MENU_ITEM
Dim ItemCount As Long
Dim HotItem As Long     'Highlighted item (1-based), 0 = none.
Dim IsOpen As Boolean
Dim KeepClickFromWnd As Long  'A click on this window only closes the menu (see Form_MouseDown).

Friend Sub MenuClear()
  ItemCount = 0
  HotItem = 0
  DestroyItemWindows
End Sub

'A click outside the menu is passed on to the window under the cursor, except to this one (0 = none).
Friend Property Let KeepClickFrom(ByVal hWnd As Long)
  KeepClickFromWnd = hWnd
End Property

Friend Sub MenuAdd(Text As String, ByVal Id As Long, Optional ByVal Checked As Boolean = False, Optional ByVal Tag As String = "")
  AddItem Text, Id, Checked, False
  Items(ItemCount).Tag = Tag
End Sub

Friend Sub MenuAddSeparator()
  AddItem "", 0, False, True
End Sub

Friend Sub MenuAddHeading(Text As String)
  AddItem Text, 0, False, False
  Items(ItemCount).Heading = True
End Sub

Private Sub AddItem(Text As String, ByVal Id As Long, ByVal Checked As Boolean, ByVal Separator As Boolean)
  ItemCount = (ItemCount + 1)
  If ItemCount = 1 Then
    ReDim Items(1 To 8) As MENU_ITEM
  ElseIf ItemCount > UBound(Items) Then
    ReDim Preserve Items(1 To (UBound(Items) * 2)) As MENU_ITEM
  End If
  Items(ItemCount).Text = Text
  Items(ItemCount).Id = Id
  Items(ItemCount).Checked = Checked
  Items(ItemCount).Separator = Separator
  Items(ItemCount).Heading = False
  Items(ItemCount).Tag = ""
End Sub

'Opens the menu at the cursor, inside the screen, in front of OwnerForm.
Friend Sub MenuShow(OwnerForm As Form)
  Dim px As Long, py As Long, i As Long, w As Long, h As Long, tw As Long
  Dim p As POINTAPI, X As Long, Y As Long, sx As Long, sy As Long, sw As Long, sh As Long
  If ItemCount = 0 Then Exit Sub
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  w = (MIN_WIDTH_PX * px)
  h = (EDGE_PX * py)
  For i = 1 To ItemCount
    Items(i).Top = h
    If Items(i).Separator = True Then
      Items(i).Height = (SEPARATOR_HEIGHT_PX * py)
    Else
      Items(i).Height = (ITEM_HEIGHT_PX * py)
      tw = (ItemTextWidth(Items(i).Text) + ((TEXT_LEFT_PX + TEXT_RIGHT_PX) * px))
      If Len(Items(i).Tag) > 0 Then tw = (tw + DrawTextWidth("  " & Items(i).Tag, Me.Font))
      If tw > w Then w = tw
    End If
    h = (h + Items(i).Height)
  Next
  h = (h + (EDGE_PX * py))
  Call GetCursorPos(p)
  X = (p.X * px)
  Y = (p.Y * py)
  sx = (GetSystemMetrics(SM_XVIRTUALSCREEN) * px)
  sy = (GetSystemMetrics(SM_YVIRTUALSCREEN) * py)
  sw = (GetSystemMetrics(SM_CXVIRTUALSCREEN) * px)
  sh = (GetSystemMetrics(SM_CYVIRTUALSCREEN) * py)
  If (sw > 0) And (sh > 0) Then
    If (X + w) > (sx + sw) Then X = ((sx + sw) - w)
    If (Y + h) > (sy + sh) Then Y = ((sy + sh) - h)
    If X < sx Then X = sx
    If Y < sy Then Y = sy
  End If
  HotItem = 0
  IsOpen = True
  Me.Move X, Y, w, h
  MakeItemWindows (w \ px)
  DrawMenu
  Me.Show vbModeless, OwnerForm
  WindowOnTop Me.hWnd, True
  Call SetForegroundWindow(Me.hWnd)
  On Error Resume Next
  Me.SetFocus
  On Error GoTo 0
  Call SetCapture(Me.hWnd)
  WatchTimer.Enabled = True
End Sub

'Closes the menu. Id <> 0: the user chose that item.
Private Sub CloseMenu(ByVal Id As Long)
  If IsOpen = False Then Exit Sub
  IsOpen = False
  WatchTimer.Enabled = False
  Call ReleaseCapture
  Me.Hide
  If Id <> 0 Then RaiseEvent Chosen(Id)
End Sub

Private Sub DrawMenu()
  Dim px As Long, py As Long, i As Long, w As Long, h As Long, Y As Long, c As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  w = Me.ScaleWidth
  h = Me.ScaleHeight
  Me.Cls
  Me.Line (0, 0)-((w - px), (h - py)), COLOR_OUTLINE_LIGHT, B
  For i = 1 To ItemCount
    If Items(i).Separator = True Then
      Y = (Items(i).Top + ((Items(i).Height \ py) \ 2) * py)
      Me.Line ((px * 6), Y)-((w - (px * 6)), Y), COLOR_OUTLINE_LIGHT
    Else
      If Items(i).Heading = True Then
        Me.ForeColor = COLOR_TEXT_DISABLED
      ElseIf i = HotItem Then
        Me.Line ((px * 2), Items(i).Top)-((w - (px * 3)), ((Items(i).Top + Items(i).Height) - py)), COLOR_BUTTON_HOVER, BF
        Me.ForeColor = COLOR_TEXT_HOVER
      Else
        Me.ForeColor = COLOR_TEXT
      End If
      If Len(Items(i).Tag) > 0 Then
        Me.CurrentX = ((w - (TEXT_RIGHT_PX * px)) - DrawTextWidth(Items(i).Tag, Me.Font))
        Me.CurrentY = (Items(i).Top + ((Items(i).Height - Me.TextHeight(Items(i).Tag)) \ 2))
        c = Me.ForeColor
        Me.ForeColor = COLOR_YELLOW
        PrintW Me.hDC, Me.CurrentX, Me.CurrentY, Items(i).Tag, Me.Font, Me.ForeColor
        Me.ForeColor = c
      End If
      If Items(i).Checked = True Then
        Y = (Items(i).Top + ((Items(i).Height - (py * 8)) \ 2))
        Me.Line ((px * 9), Y)-((px * 16), (Y + (py * 7))), COLOR_GREEN, BF
      End If
      Me.CurrentX = (TEXT_LEFT_PX * px)
      Me.CurrentY = (Items(i).Top + ((Items(i).Height - Me.TextHeight(Items(i).Text)) \ 2))
      PrintItemText Me.CurrentX, Me.CurrentY, Items(i).Text
    End If
  Next
End Sub

'An item's text in columns: each vbTab ends a column as wide as its characters in columns of the font's "0" (the
'caller pads it with spaces to that width). Consolas draws such text (ASCII) exactly that wide, but some characters
'wider (CJK, which font linking takes from another font): the next column still starts in its place, and a column
'drawn wider than its place is cut to one column less, as PadRight cuts (WORKPLAN T1.12). The last column is
'drawn whole.
Private Sub PrintItemText(ByVal X As Single, ByVal Y As Single, Text As String)
  Dim cols() As String, k As Long, cw As Long, s As String
  cols = Split(Text, vbTab)
  cw = DrawTextWidth("0", Me.Font)
  For k = 0 To UBound(cols)
    s = cols(k)
    If k < UBound(cols) Then
      If DrawTextWidth(s, Me.Font) > (Len(s) * cw) Then s = Left$(s, DrawTextFit(s, Me.Font, ((Len(s) - 1) * cw)))
    End If
    PrintW Me.hDC, X, Y, s, Me.Font, Me.ForeColor
    X = (X + (Len(cols(k)) * cw))
  Next k
End Sub

'Width in twips of an item's text in columns (PrintItemText).
Private Function ItemTextWidth(Text As String) As Long
  Dim cols() As String, k As Long, cw As Long
  cols = Split(Text, vbTab)
  If UBound(cols) < 0 Then Exit Function
  cw = DrawTextWidth("0", Me.Font)
  For k = 0 To (UBound(cols) - 1)
    ItemTextWidth = (ItemTextWidth + (Len(cols(k)) * cw))
  Next k
  ItemTextWidth = (ItemTextWidth + DrawTextWidth(cols(UBound(cols)), Me.Font))
End Function

'The hidden item windows (see the declarations), Width pixels wide.
Private Sub MakeItemWindows(ByVal Width As Long)
  Dim i As Long, py As Long, cls As String
  DestroyItemWindows
  py = Screen.TwipsPerPixelY
  cls = "STATIC"
  ReDim ItemWnds(1 To ItemCount)
  For i = 1 To ItemCount
    If Items(i).Separator = False Then
      ItemWnds(i) = CreateWindowExW(0, StrPtr(cls), StrPtr(Items(i).Text), WS_CHILD, 0, (Items(i).Top \ py), Width, (Items(i).Height \ py), Me.hWnd, 0, App.hInstance, 0)
    End If
  Next i
  ItemWndCount = ItemCount
End Sub

Private Sub DestroyItemWindows()
  Dim i As Long
  For i = 1 To ItemWndCount
    If ItemWnds(i) <> 0 Then Call DestroyWindow(ItemWnds(i))
  Next i
  ItemWndCount = 0
End Sub

'Item (1-based) at a point in twips; 0 = none, a separator, or outside the menu.
Private Function ItemAt(ByVal X As Single, ByVal Y As Single) As Long
  Dim i As Long
  If (X < 0) Or (X >= Me.ScaleWidth) Or (Y < 0) Or (Y >= Me.ScaleHeight) Then Exit Function
  For i = 1 To ItemCount
    If (Y >= Items(i).Top) And (Y < (Items(i).Top + Items(i).Height)) Then
      If (Items(i).Separator = False) And (Items(i).Heading = False) Then ItemAt = i
      Exit Function
    End If
  Next
End Function

Private Function IsInside(ByVal X As Single, ByVal Y As Single) As Boolean
  IsInside = ((X >= 0) And (X < Me.ScaleWidth) And (Y >= 0) And (Y < Me.ScaleHeight))
End Function

Private Sub SetHot(ByVal NewHot As Long)
  If NewHot = HotItem Then Exit Sub
  HotItem = NewHot
  DrawMenu
End Sub

'Moves the highlight to the next (Direction 1) or previous (-1) item that can be chosen, wrapping around.
Private Sub MoveHot(ByVal Direction As Long)
  Dim i As Long, n As Long
  If ItemCount = 0 Then Exit Sub
  i = HotItem
  If (i = 0) And (Direction < 0) Then i = (ItemCount + 1)
  For n = 1 To ItemCount
    i = (i + Direction)
    If i > ItemCount Then i = 1
    If i < 1 Then i = ItemCount
    If (Items(i).Separator = False) And (Items(i).Heading = False) Then
      SetHot i
      Exit Sub
    End If
  Next
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If IsOpen = False Then Exit Sub
  Select Case KeyCode
    Case vbKeyEscape
      CloseMenu 0
    Case vbKeyDown
      MoveHot 1
    Case vbKeyUp
      MoveHot -1
    Case vbKeyReturn, vbKeySpace
      If HotItem > 0 Then CloseMenu Items(HotItem).Id
  End Select
  KeyCode = 0
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  Dim p As POINTAPI, hUnder As Long
  If IsOpen = False Then Exit Sub
  If IsInside(X, Y) = True Then Exit Sub
  'A click outside closes the menu. The menu held the mouse, so the window under the cursor has not
  'seen the click: it is sent on (the button is still down, the user's release completes it), so that
  'for example the main window's close button works with one click. Only the window named in
  'KeepClickFrom does not get it: there the click would do something the user did not ask for.
  CloseMenu 0
  If Button <> vbLeftButton Then Exit Sub
  Call GetCursorPos(p)
  hUnder = WindowFromPoint(p.X, p.Y)
  If (hUnder <> 0) And (hUnder <> KeepClickFromWnd) Then Call mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If IsOpen = False Then Exit Sub
  SetHot ItemAt(X, Y)
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  Dim i As Long
  If IsOpen = False Then Exit Sub
  i = ItemAt(X, Y)
  If i > 0 Then
    CloseMenu Items(i).Id
  Else
    Call SetCapture(Me.hWnd)  'VB let go of the capture with the button; the menu is still open.
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  DestroyItemWindows
  WatchTimer.Enabled = False
  IsOpen = False
End Sub

'Another window came to the front (Alt+Tab, a click on the taskbar, a message box): close the menu.
Private Sub WatchTimer_Timer()
  If IsOpen = False Then
    WatchTimer.Enabled = False
  ElseIf GetForegroundWindow() <> Me.hWnd Then
    CloseMenu 0
  End If
End Sub
