VERSION 5.00
Begin VB.UserControl ucMultiGridCombo 
   ClientHeight    =   315
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   ScaleHeight     =   315
   ScaleWidth      =   3000
   Begin VB.CommandButton cmdDrop 
      Caption         =   "v"
      Height          =   315
      Left            =   2655
      TabIndex        =   1
      Top             =   0
      Width           =   345
   End
   Begin VB.TextBox txtDisplay 
      Height          =   315
      Left            =   0
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   0
      Width           =   2655
   End
End
Attribute VB_Name = "ucMultiGridCombo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Declare Function ClientToScreen Lib "user32" (ByVal hwnd As Long, lpPoint As POINTAPI) As Long

Private m_Items As Collection
Private m_ColumnHeaders As Collection
Private m_ColumnWidths As Collection
Private m_TextSeparator As String
Private m_DropDownHeight As Long
Private m_DropDownWidth As Long
Private m_TreeColumn As Long
Private m_DisplayTextColumn As Long
Private m_ValueColumn As Long
Private m_DropDownOnTextClick As Boolean
Private m_DropDownOnFocus As Boolean
Private m_DropDownOnKeyboard As Boolean
Private m_ShowDropButton As Boolean
Private m_Popup As frmMGCComboPopup
Private m_SkipNextFocusDrop As Boolean

Public Event DropDown()
Public Event CloseUp()
Public Event SelectionChanged(ByVal DisplayText As String, ByVal SelectedKeys As String, ByVal SelectedValues As String)

Private Sub UserControl_Initialize()
    Set m_Items = New Collection
    Set m_ColumnHeaders = New Collection
    Set m_ColumnWidths = New Collection
    m_TextSeparator = "; "
    m_DropDownHeight = 3000
    m_DropDownWidth = 0
    m_TreeColumn = 1
    m_DisplayTextColumn = 1
    m_ValueColumn = 0
    m_DropDownOnTextClick = True
    m_DropDownOnFocus = False
    m_DropDownOnKeyboard = True
    m_ShowDropButton = True
End Sub

Private Sub UserControl_InitProperties()
    txtDisplay.Locked = True
    txtDisplay.Text = ""
    cmdDrop.Caption = "v"
    cmdDrop.TabStop = False
    m_DropDownOnTextClick = True
    m_DropDownOnFocus = False
    m_DropDownOnKeyboard = True
    m_ShowDropButton = True
    UserControl_Resize
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    m_TextSeparator = PropBag.ReadProperty("TextSeparator", "; ")
    m_DropDownHeight = PropBag.ReadProperty("DropDownHeight", 3000)
    m_DropDownWidth = PropBag.ReadProperty("DropDownWidth", 0)
    m_TreeColumn = PropBag.ReadProperty("TreeColumn", 1)
    m_DisplayTextColumn = PropBag.ReadProperty("DisplayTextColumn", 1)
    m_ValueColumn = PropBag.ReadProperty("ValueColumn", 0)
    m_DropDownOnTextClick = PropBag.ReadProperty("DropDownOnTextClick", True)
    m_DropDownOnFocus = PropBag.ReadProperty("DropDownOnFocus", False)
    m_DropDownOnKeyboard = PropBag.ReadProperty("DropDownOnKeyboard", True)
    m_ShowDropButton = PropBag.ReadProperty("ShowDropButton", True)
    cmdDrop.TabStop = False
    UserControl_Resize
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "TextSeparator", m_TextSeparator, "; "
    PropBag.WriteProperty "DropDownHeight", m_DropDownHeight, 3000
    PropBag.WriteProperty "DropDownWidth", m_DropDownWidth, 0
    PropBag.WriteProperty "TreeColumn", m_TreeColumn, 1
    PropBag.WriteProperty "DisplayTextColumn", m_DisplayTextColumn, 1
    PropBag.WriteProperty "ValueColumn", m_ValueColumn, 0
    PropBag.WriteProperty "DropDownOnTextClick", m_DropDownOnTextClick, True
    PropBag.WriteProperty "DropDownOnFocus", m_DropDownOnFocus, False
    PropBag.WriteProperty "DropDownOnKeyboard", m_DropDownOnKeyboard, True
    PropBag.WriteProperty "ShowDropButton", m_ShowDropButton, True
End Sub

Private Sub UserControl_Resize()
    On Error Resume Next

    If m_ShowDropButton Then
        cmdDrop.Visible = True
        cmdDrop.Move UserControl.ScaleWidth - 345, 0, 345, UserControl.ScaleHeight
        txtDisplay.Move 0, 0, UserControl.ScaleWidth - cmdDrop.Width, UserControl.ScaleHeight
    Else
        cmdDrop.Visible = False
        txtDisplay.Move 0, 0, UserControl.ScaleWidth, UserControl.ScaleHeight
    End If
End Sub

Private Sub cmdDrop_Click()
    ShowDropDown
End Sub

Private Sub txtDisplay_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton And m_DropDownOnTextClick Then
        m_SkipNextFocusDrop = True
        ShowDropDown True
    End If
End Sub

Private Sub txtDisplay_GotFocus()
    If m_SkipNextFocusDrop Then
        m_SkipNextFocusDrop = False
        Exit Sub
    End If

    If m_DropDownOnFocus Then ShowDropDown True
End Sub

Private Sub txtDisplay_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeySpace Then
        If Not m_Popup Is Nothing Then
            m_Popup.ToggleCurrentRowFromKeyboard
            KeyCode = 0
            Exit Sub
        ElseIf m_DropDownOnKeyboard Then
            ShowDropDown True
            KeyCode = 0
            Exit Sub
        End If
    End If

    If Not m_DropDownOnKeyboard Then Exit Sub

    If KeyCode = vbKeyF4 _
       Or KeyCode = vbKeyReturn _
       Or (KeyCode = vbKeyDown And (Shift And vbAltMask) <> 0) Then
        ShowDropDown True
        KeyCode = 0
    ElseIf KeyCode = vbKeyEscape Then
        CloseDropDown
        KeyCode = 0
    End If
End Sub

Public Property Get DropDownOnTextClick() As Boolean
    DropDownOnTextClick = m_DropDownOnTextClick
End Property

Public Property Let DropDownOnTextClick(ByVal v As Boolean)
    m_DropDownOnTextClick = v
    PropertyChanged "DropDownOnTextClick"
End Property

Public Property Get DropDownOnFocus() As Boolean
    DropDownOnFocus = m_DropDownOnFocus
End Property

Public Property Let DropDownOnFocus(ByVal v As Boolean)
    m_DropDownOnFocus = v
    PropertyChanged "DropDownOnFocus"
End Property

Public Property Get DropDownOnKeyboard() As Boolean
    DropDownOnKeyboard = m_DropDownOnKeyboard
End Property

Public Property Let DropDownOnKeyboard(ByVal v As Boolean)
    m_DropDownOnKeyboard = v
    PropertyChanged "DropDownOnKeyboard"
End Property

Public Property Get ShowDropButton() As Boolean
    ShowDropButton = m_ShowDropButton
End Property

Public Property Let ShowDropButton(ByVal v As Boolean)
    m_ShowDropButton = v
    UserControl_Resize
    PropertyChanged "ShowDropButton"
End Property

Public Property Get TextSeparator() As String
    TextSeparator = m_TextSeparator
End Property

Public Property Let TextSeparator(ByVal v As String)
    m_TextSeparator = v
    UpdateDisplayText
    PropertyChanged "TextSeparator"
End Property

Public Property Get DropDownHeight() As Long
    DropDownHeight = m_DropDownHeight
End Property

Public Property Let DropDownHeight(ByVal v As Long)
    If v < 900 Then v = 900
    m_DropDownHeight = v
    PropertyChanged "DropDownHeight"
End Property

Public Property Get DropDownWidth() As Long
    DropDownWidth = m_DropDownWidth
End Property

Public Property Let DropDownWidth(ByVal v As Long)
    m_DropDownWidth = v
    PropertyChanged "DropDownWidth"
End Property

' Colonna utente, 1-based, su cui disegnare la gerarchia. 0 = nessuna gerarchia.
Public Property Get TreeColumn() As Long
    TreeColumn = m_TreeColumn
End Property

Public Property Let TreeColumn(ByVal v As Long)
    If v < 0 Then v = 0
    m_TreeColumn = v
    PropertyChanged "TreeColumn"
End Property

' Colonna utente, 1-based, usata per il testo mostrato nella parte combo.
Public Property Get DisplayTextColumn() As Long
    DisplayTextColumn = m_DisplayTextColumn
End Property

Public Property Let DisplayTextColumn(ByVal v As Long)
    If v < 1 Then v = 1
    m_DisplayTextColumn = v
    UpdateDisplayText
    PropertyChanged "DisplayTextColumn"
End Property

' Colonna utente, 1-based, usata da SelectedValues. 0 = restituisce le Key.
Public Property Get ValueColumn() As Long
    ValueColumn = m_ValueColumn
End Property

Public Property Let ValueColumn(ByVal v As Long)
    If v < 0 Then v = 0
    m_ValueColumn = v
    PropertyChanged "ValueColumn"
End Property

Public Property Get DisplayText() As String
    DisplayText = txtDisplay.Text
End Property

Public Property Get ColumnCount() As Long
    ColumnCount = m_ColumnHeaders.Count
End Property

Public Sub Clear()
    Set m_Items = New Collection
    UpdateDisplayText
End Sub

Public Sub ClearColumns()
    Set m_ColumnHeaders = New Collection
    Set m_ColumnWidths = New Collection
    m_TreeColumn = 1
    m_DisplayTextColumn = 1
    m_ValueColumn = 0
End Sub

Public Function AddColumn(ByVal Header As String, Optional ByVal WidthTwips As Long = 1200) As Long
    If WidthTwips < 0 Then WidthTwips = 0
    m_ColumnHeaders.Add Header
    m_ColumnWidths.Add CLng(WidthTwips)
    AddColumn = m_ColumnHeaders.Count
End Function

Public Sub SetColumnHeader(ByVal ColumnIndex As Long, ByVal Header As String)
    CheckColumnIndex ColumnIndex
    ReplaceCollectionValue m_ColumnHeaders, ColumnIndex, Header
End Sub

Public Sub SetColumnWidth(ByVal ColumnIndex As Long, ByVal WidthTwips As Long)
    CheckColumnIndex ColumnIndex
    If WidthTwips < 0 Then WidthTwips = 0
    ReplaceCollectionValue m_ColumnWidths, ColumnIndex, CLng(WidthTwips)
End Sub

' Nuova API: ogni riga e una sequenza di valori, uno per ogni colonna definita con AddColumn.
' Esempio: AddRow "IT", "EU", True, True, "Italia", "Stato", "ITA", "Note"
Public Function AddRow(ByVal Key As String, _
                       ByVal ParentKey As String, _
                       ByVal Checked As Boolean, _
                       ByVal Expanded As Boolean, _
                       ParamArray Values() As Variant) As cMGCItem
    Dim it As cMGCItem
    Dim i As Long

    If Len(Key) = 0 Then Err.Raise 5, "ucMultiGridCombo.AddRow", "Key obbligatoria"

    Set it = New cMGCItem
    it.Key = Key
    it.ParentKey = ParentKey
    it.Checked = Checked
    it.Expanded = Expanded

    On Error GoTo NoValues
    For i = LBound(Values) To UBound(Values)
        it.SetValue i - LBound(Values) + 1, CStr(Values(i))
    Next
NoValues:
    On Error GoTo 0

    m_Items.Add it, CollectionKey(Key)
    Set AddRow = it

    UpdateDisplayText
End Function

' Versione comoda quando i valori arrivano gia in un array Variant.
Public Function AddRowArray(ByVal Key As String, _
                            ByVal ParentKey As String, _
                            ByVal Values As Variant, _
                            Optional ByVal Checked As Boolean = False, _
                            Optional ByVal Expanded As Boolean = True) As cMGCItem
    Dim it As cMGCItem
    Dim i As Long
    Dim n As Long

    If Len(Key) = 0 Then Err.Raise 5, "ucMultiGridCombo.AddRowArray", "Key obbligatoria"

    Set it = New cMGCItem
    it.Key = Key
    it.ParentKey = ParentKey
    it.Checked = Checked
    it.Expanded = Expanded

    If IsArray(Values) Then
        For i = LBound(Values) To UBound(Values)
            n = n + 1
            it.SetValue n, CStr(Values(i))
        Next
    End If

    m_Items.Add it, CollectionKey(Key)
    Set AddRowArray = it

    UpdateDisplayText
End Function

Public Sub SetCell(ByVal Key As String, ByVal ColumnIndex As Long, ByVal Text As String)
    Dim it As cMGCItem

    CheckColumnIndex ColumnIndex
    Set it = GetItemByKey(Key)
    If it Is Nothing Then Exit Sub

    it.SetValue ColumnIndex, Text
    UpdateDisplayText
End Sub

Public Function Cell(ByVal Key As String, ByVal ColumnIndex As Long) As String
    Dim it As cMGCItem

    CheckColumnIndex ColumnIndex
    Set it = GetItemByKey(Key)
    If Not it Is Nothing Then Cell = it.Value(ColumnIndex)
End Function

Public Function SelectedKeys(Optional ByVal Separator As String = ",") As String
    Dim it As cMGCItem
    Dim s As String

    For Each it In m_Items
        If it.Checked Then
            If Len(s) > 0 Then s = s & Separator
            s = s & it.Key
        End If
    Next

    SelectedKeys = s
End Function

Public Function SelectedValues(Optional ByVal Separator As String = ",") As String
    Dim it As cMGCItem
    Dim s As String

    For Each it In m_Items
        If it.Checked Then
            If Len(s) > 0 Then s = s & Separator
            s = s & RowValueText(it)
        End If
    Next

    SelectedValues = s
End Function

Public Function IsChecked(ByVal Key As String) As Boolean
    Dim it As cMGCItem
    Set it = GetItemByKey(Key)
    If Not it Is Nothing Then IsChecked = it.Checked
End Function

Public Sub SetChecked(ByVal Key As String, ByVal Checked As Boolean)
    Dim it As cMGCItem
    Set it = GetItemByKey(Key)
    If it Is Nothing Then Exit Sub
    it.Checked = Checked
    UpdateDisplayText
    RaiseEvent SelectionChanged(txtDisplay.Text, SelectedKeys(","), SelectedValues(","))
End Sub

Public Sub ShowDropDown(Optional ByVal ForceOpen As Boolean = False)
    Dim pt As POINTAPI
    Dim w As Long

    If Not m_Popup Is Nothing Then
        If ForceOpen Then Exit Sub
        On Error Resume Next
        Unload m_Popup
        Set m_Popup = Nothing
        On Error GoTo 0
        Exit Sub
    End If

    Set m_Popup = New frmMGCComboPopup
    m_Popup.Bind Me

    pt.X = 0
    pt.Y = UserControl.ScaleY(UserControl.ScaleHeight, UserControl.ScaleMode, vbPixels)
    ClientToScreen UserControl.hwnd, pt

    If m_DropDownWidth > 0 Then
        w = m_DropDownWidth
    Else
        w = UserControl.Width
    End If

    m_Popup.Move pt.X * Screen.TwipsPerPixelX, pt.Y * Screen.TwipsPerPixelY, w, m_DropDownHeight
    m_Popup.Show vbModeless
    DoEvents
    m_Popup.FocusGrid
    RaiseEvent DropDown
End Sub

Public Sub CloseDropDown()
    On Error Resume Next
    If Not m_Popup Is Nothing Then
        Unload m_Popup
        Set m_Popup = Nothing
    End If
    RaiseEvent CloseUp
End Sub

Friend Function VisibleItems() As Collection
    Dim out As Collection
    Dim it As cMGCItem

    RecalcLevels
    Set out = New Collection

    For Each it In m_Items
        If Len(it.ParentKey) = 0 Or GetItemByKey(it.ParentKey) Is Nothing Then
            AddVisibleBranch out, it
        End If
    Next

    Set VisibleItems = out
End Function

Friend Function GetItemByKey(ByVal Key As String) As cMGCItem
    On Error Resume Next
    Set GetItemByKey = m_Items(CollectionKey(Key))
    On Error GoTo 0
End Function

Friend Function HasChildren(ByVal Key As String) As Boolean
    Dim it As cMGCItem
    For Each it In m_Items
        If it.ParentKey = Key Then
            HasChildren = True
            Exit Function
        End If
    Next
End Function

Friend Sub ToggleChecked(ByVal Key As String)
    Dim it As cMGCItem
    Set it = GetItemByKey(Key)
    If it Is Nothing Then Exit Sub

    it.Checked = Not it.Checked
    UpdateDisplayText
    RaiseEvent SelectionChanged(txtDisplay.Text, SelectedKeys(","), SelectedValues(","))
End Sub

Friend Sub ToggleExpanded(ByVal Key As String)
    Dim it As cMGCItem
    Set it = GetItemByKey(Key)
    If it Is Nothing Then Exit Sub

    it.Expanded = Not it.Expanded
End Sub

Friend Function GridKeyColumn() As Long
    GridKeyColumn = m_ColumnHeaders.Count + 1
End Function

Friend Function GridIsTreeColumn(ByVal GridCol As Long) As Boolean
    GridIsTreeColumn = (m_TreeColumn > 0 And GridCol = m_TreeColumn)
End Function

Friend Function GridColumnHeader(ByVal GridCol As Long) As String
    If GridCol = 0 Then
        GridColumnHeader = "Sel"
    ElseIf GridCol >= 1 And GridCol <= m_ColumnHeaders.Count Then
        GridColumnHeader = CStr(m_ColumnHeaders(GridCol))
    End If
End Function

Friend Function GridColumnWidth(ByVal GridCol As Long) As Long
    If GridCol = 0 Then
        GridColumnWidth = 600
    ElseIf GridCol >= 1 And GridCol <= m_ColumnWidths.Count Then
        GridColumnWidth = CLng(m_ColumnWidths(GridCol))
    Else
        GridColumnWidth = 1200
    End If
End Function

Friend Function GridCellText(ByVal it As cMGCItem, ByVal GridCol As Long) As String
    If GridCol = 0 Then
        GridCellText = IIf(it.Checked, "[x]", "[ ]")
    Else
        GridCellText = it.Value(GridCol)
        If GridIsTreeColumn(GridCol) Then
            GridCellText = HierarchyPrefix(it) & GridCellText
        End If
    End If
End Function

Private Function HierarchyPrefix(ByVal it As cMGCItem) As String
    Dim sym As String

    If m_TreeColumn = 0 Then Exit Function

    If HasChildren(it.Key) Then
        If it.Expanded Then
            sym = "- "
        Else
            sym = "+ "
        End If
    Else
        sym = "  "
    End If

    HierarchyPrefix = Space$(it.Level * 4) & sym
End Function

Private Sub AddVisibleBranch(ByVal out As Collection, ByVal parent As cMGCItem)
    Dim it As cMGCItem

    out.Add parent
    If Not parent.Expanded Then Exit Sub

    For Each it In m_Items
        If it.ParentKey = parent.Key Then
            AddVisibleBranch out, it
        End If
    Next
End Sub

Private Sub RecalcLevels()
    Dim it As cMGCItem
    For Each it In m_Items
        it.Level = ResolveLevel(it.ParentKey, 0)
    Next
End Sub

Private Function ResolveLevel(ByVal ParentKey As String, ByVal Depth As Long) As Long
    Dim p As cMGCItem

    If Len(ParentKey) = 0 Or Depth > 64 Then
        ResolveLevel = 0
        Exit Function
    End If

    Set p = GetItemByKey(ParentKey)
    If p Is Nothing Then
        ResolveLevel = 0
    Else
        ResolveLevel = 1 + ResolveLevel(p.ParentKey, Depth + 1)
    End If
End Function

Private Function CollectionKey(ByVal Key As String) As String
    CollectionKey = "K_" & Key
End Function

Private Sub UpdateDisplayText()
    Dim it As cMGCItem
    Dim s As String

    For Each it In m_Items
        If it.Checked Then
            If Len(s) > 0 Then s = s & m_TextSeparator
            s = s & RowDisplayText(it)
        End If
    Next

    txtDisplay.Text = s
End Sub

Private Function RowDisplayText(ByVal it As cMGCItem) As String
    If m_DisplayTextColumn >= 1 And m_DisplayTextColumn <= m_ColumnHeaders.Count Then
        RowDisplayText = it.Value(m_DisplayTextColumn)
    End If

    If Len(RowDisplayText) = 0 Then RowDisplayText = it.Key
End Function

Private Function RowValueText(ByVal it As cMGCItem) As String
    If m_ValueColumn >= 1 And m_ValueColumn <= m_ColumnHeaders.Count Then
        RowValueText = it.Value(m_ValueColumn)
    Else
        RowValueText = it.Key
    End If
End Function

Private Sub CheckColumnIndex(ByVal ColumnIndex As Long)
    If ColumnIndex < 1 Or ColumnIndex > m_ColumnHeaders.Count Then
        Err.Raise 9, "ucMultiGridCombo", "ColumnIndex fuori intervallo"
    End If
End Sub

Private Sub ReplaceCollectionValue(ByVal col As Collection, ByVal Index As Long, ByVal Value As Variant)
    col.Remove Index
    If Index <= col.Count Then
        col.Add Value, , Index
    Else
        col.Add Value
    End If
End Sub
