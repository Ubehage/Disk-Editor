VERSION 5.00
Begin VB.UserControl LabelW
   AutoRedraw      =   -1  'True
   BackColor       =   &H00202020&
   CanGetFocus     =   0   'False
   ClientHeight    =   225
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00E0E0E0&
   ScaleHeight     =   225
   ScaleWidth      =   3000
End
Attribute VB_Name = "LabelW"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'One line of text in UTF-16 (WORKPLAN T1.11), in place of a VB.Label: a VB Label is ANSI and shows "?" for
'every character outside the code page. Drawn as a transparent Label on a frame: its background is the
'frame's (COLOR_BACKGROUND), its text starts at its top-left corner and is cut at its right edge. It takes
'no focus and no Tab stop. Unlike a VB Label, "&" is shown as it is (no access key).

Private Const PROPNAME_CAPTION As String = "Caption"
Private Const PROPNAME_FORECOLOR As String = "ForeColor"
Private Const PROPNAME_FONTNAME As String = "FontName"
Private Const PROPNAME_FONTSIZE As String = "FontSize"
Private Const PROPNAME_FONTBOLD As String = "FontBold"

Dim m_Caption As String

Public Property Get Caption() As String
  Caption = m_Caption
End Property
Public Property Let Caption(ByVal New_Caption As String)
  If m_Caption = New_Caption Then Exit Property
  m_Caption = New_Caption
  SetHiddenText UserControl.hWnd, m_Caption
  PropertyChanged PROPNAME_CAPTION
  Refresh
End Property

Public Property Get ForeColor() As OLE_COLOR
  ForeColor = UserControl.ForeColor
End Property
Public Property Let ForeColor(ByVal New_ForeColor As OLE_COLOR)
  UserControl.ForeColor = New_ForeColor
  PropertyChanged PROPNAME_FORECOLOR
  Refresh
End Property

Public Property Get FontName() As String
  FontName = UserControl.Font.Name
End Property
Public Property Let FontName(ByVal New_FontName As String)
  UserControl.Font.Name = New_FontName
  PropertyChanged PROPNAME_FONTNAME
  Refresh
End Property

Public Property Get FontSize() As Single
  FontSize = UserControl.Font.Size
End Property
Public Property Let FontSize(ByVal New_FontSize As Single)
  UserControl.Font.Size = New_FontSize
  PropertyChanged PROPNAME_FONTSIZE
  Refresh
End Property

Public Property Get FontBold() As Boolean
  FontBold = UserControl.Font.Bold
End Property
Public Property Let FontBold(ByVal New_FontBold As Boolean)
  UserControl.Font.Bold = New_FontBold
  PropertyChanged PROPNAME_FONTBOLD
  Refresh
End Property

'Text cut with "..." to the label's width, measured in its font, so also where a character is wider than one
'column (CJK in Consolas, WORKPLAN T1.12). Text in Consolas is cut as by character count before.
Public Function FitText(ByVal Text As String) As String
  Dim w As Long, n As Long
  w = UserControl.Width
  If DrawTextWidth(Text, UserControl.Font) <= w Then
    FitText = Text
    Exit Function
  End If
  n = DrawTextFit(Text, UserControl.Font, (w - DrawTextWidth("...", UserControl.Font)))
  If n > 0 Then FitText = (Left$(Text, n) & "...") Else FitText = Left$(Text, DrawTextFit(Text, UserControl.Font, w))
End Function

Public Sub Refresh()
  UserControl.Cls
  UserControl.CurrentX = 0
  UserControl.CurrentY = 0
  PrintW UserControl.hDC, UserControl.CurrentX, UserControl.CurrentY, m_Caption, UserControl.Font, UserControl.ForeColor
End Sub

Private Sub UserControl_InitProperties()
  m_Caption = ""
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  m_Caption = PropBag.ReadProperty(PROPNAME_CAPTION, "")
  SetHiddenText UserControl.hWnd, m_Caption
  UserControl.ForeColor = PropBag.ReadProperty(PROPNAME_FORECOLOR, COLOR_TEXT)
  UserControl.Font.Name = PropBag.ReadProperty(PROPNAME_FONTNAME, "Consolas")
  UserControl.Font.Size = PropBag.ReadProperty(PROPNAME_FONTSIZE, 9)
  UserControl.Font.Bold = PropBag.ReadProperty(PROPNAME_FONTBOLD, False)
  Refresh
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
  PropBag.WriteProperty PROPNAME_CAPTION, m_Caption, ""
  PropBag.WriteProperty PROPNAME_FORECOLOR, UserControl.ForeColor, COLOR_TEXT
  PropBag.WriteProperty PROPNAME_FONTNAME, UserControl.Font.Name, "Consolas"
  PropBag.WriteProperty PROPNAME_FONTSIZE, UserControl.Font.Size, 9
  PropBag.WriteProperty PROPNAME_FONTBOLD, UserControl.Font.Bold, False
End Sub

Private Sub UserControl_Resize()
  Refresh
End Sub

Private Sub UserControl_Show()
  Refresh
End Sub
