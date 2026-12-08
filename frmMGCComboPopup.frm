VERSION 5.00
Begin VB.Form frmMGCComboPopup 
   BorderStyle     =   0  'None
   Caption         =   ""
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdClose 
      Caption         =   "Chiudi"
      Height          =   345
      Left            =   3900
      TabIndex        =   1
      Top             =   2625
      Width           =   855
   End
End
Attribute VB_Name = "frmMGCComboPopup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mGridExt As VBControlExtender
Attribute mGridExt.VB_VarHelpID = -1
Private mGrid As Object
Private mOwner As ucMultiGridCombo
Private m_LastSpaceToggle As Single

Public Sub Bind(ByVal Owner As ucMultiGridCombo)
    Set mOwner = Owner

    If Not EnsureGrid() Then Exit Sub

    SetupGrid
    RenderGrid

    On Error Resume Next
    mGridExt.SetFocus
    mGrid.SetFocus
    On Error GoTo 0
End Sub

Public Sub FocusGrid()
    On Error Resume Next
    If Not mGridExt Is Nothing Then mGridExt.SetFocus
    If Not mGrid Is Nothing Then mGrid.SetFocus
    On Error GoTo 0
End Sub

Public Sub ToggleCurrentRowFromKeyboard()
    ToggleCurrentGridRowFromSpace
End Sub

Private Function EnsureGrid() As Boolean
    On Error GoTo EH

    If Not mGrid Is Nothing Then
        EnsureGrid = True
        Exit Function
    End If

    ' Creazione late-bound: cosi VB6 puo aprire il progetto anche se l'OCX
    ' non e ancora registrato. A runtime e richiesto VBFLXGRD18.OCX.
    Set mGridExt = Controls.Add("VBFLXGRD18.VBFlexGrid", "fgPopup")
    Set mGrid = mGridExt.Object

    mGridExt.Visible = True
    mGridExt.TabIndex = 0

    On Error Resume Next
    mGrid.TabStop = True
    On Error GoTo EH

    Form_Resize

    EnsureGrid = True
    Exit Function

EH:
    MsgBox "Impossibile creare la griglia VBFLXGRD18.VBFlexGrid." & vbCrLf & _
           "Verifica che VBFLXGRD18.OCX sia registrato correttamente." & vbCrLf & vbCrLf & _
           "Errore " & Err.Number & ": " & Err.Description, _
           vbExclamation, "MultiGridCombo"
End Function

Private Sub Form_Resize()
    On Error Resume Next
    cmdClose.Move Me.ScaleWidth - 900, Me.ScaleHeight - 360, 870, 330
    If Not mGridExt Is Nothing Then
        mGridExt.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight - cmdClose.Height - 60
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeySpace Then
        If ActiveControlName() <> "CMDCLOSE" Then
            ToggleCurrentGridRowFromSpace
            KeyCode = 0
            Exit Sub
        End If
    End If

    If KeyCode = vbKeyEscape Or KeyCode = vbKeyReturn Then
        If Not mOwner Is Nothing Then mOwner.CloseDropDown
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeySpace Then
        If ActiveControlName() <> "CMDCLOSE" Then
            ToggleCurrentGridRowFromSpace
            KeyAscii = 0
        End If
    End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeySpace Then
        If ActiveControlName() <> "CMDCLOSE" Then
            ToggleCurrentGridRowFromSpace
            KeyCode = 0
        End If
    End If
End Sub

Private Sub Form_Deactivate()
    If Not mOwner Is Nothing Then mOwner.CloseDropDown
End Sub

Private Sub cmdClose_Click()
    If Not mOwner Is Nothing Then mOwner.CloseDropDown
End Sub

Private Sub mGridExt_ObjectEvent(Info As EventInfo)
    Select Case UCase$(Info.Name)
        Case "CLICK"
            GridClick
        Case "KEYDOWN"
            GridKeyDown Info
        Case "KEYPRESS"
            GridKeyPress Info
        Case "KEYUP"
            GridKeyUp Info
    End Select
End Sub

Private Sub GridKeyDown(Info As EventInfo)
    Dim keyValue As Long

    If GetEventLong(Info, "KeyCode", 0, keyValue) Then
        If keyValue = vbKeySpace Then
            ToggleCurrentGridRowFromSpace
            SetEventLong Info, "KeyCode", 0, 0
        End If
    End If
End Sub

Private Sub GridKeyPress(Info As EventInfo)
    Dim keyValue As Long

    If GetEventLong(Info, "KeyAscii", 0, keyValue) Then
        If keyValue = vbKeySpace Then
            ToggleCurrentGridRowFromSpace
            SetEventLong Info, "KeyAscii", 0, 0
        End If
    End If
End Sub

Private Sub GridKeyUp(Info As EventInfo)
    Dim keyValue As Long

    If GetEventLong(Info, "KeyCode", 0, keyValue) Then
        If keyValue = vbKeySpace Then
            ToggleCurrentGridRowFromSpace
            SetEventLong Info, "KeyCode", 0, 0
        End If
    End If
End Sub

Private Sub GridClick()
    Dim key As String

    If mOwner Is Nothing Then Exit Sub
    If mGrid Is Nothing Then Exit Sub
    If mGrid.Row < 1 Then Exit Sub

    key = mGrid.TextMatrix(mGrid.Row, mOwner.GridKeyColumn)
    If Len(key) = 0 Then Exit Sub

    If mGrid.Col = 0 Then
        mOwner.ToggleChecked key
        RenderGridKeepPosition
    ElseIf mOwner.GridIsTreeColumn(mGrid.Col) And mOwner.HasChildren(key) Then
        mOwner.ToggleExpanded key
        RenderGridKeepPosition
    Else
        mOwner.ToggleChecked key
        RenderGridKeepPosition
    End If
End Sub

Private Sub ToggleCurrentGridRow()
    Dim key As String

    If mOwner Is Nothing Then Exit Sub
    If mGrid Is Nothing Then Exit Sub
    If mGrid.Row < 1 Then Exit Sub

    key = mGrid.TextMatrix(mGrid.Row, mOwner.GridKeyColumn)
    If Len(key) = 0 Then Exit Sub

    mOwner.ToggleChecked key
    RenderGridKeepPosition
End Sub

Private Sub ToggleCurrentGridRowFromSpace()
    If AllowSpaceToggle() Then ToggleCurrentGridRow
End Sub

Private Function AllowSpaceToggle() As Boolean
    Dim t As Single
    Dim diff As Single

    t = Timer
    diff = t - m_LastSpaceToggle
    If diff < 0 Then diff = diff + 86400!

    If diff > 0.12 Or m_LastSpaceToggle = 0 Then
        m_LastSpaceToggle = t
        AllowSpaceToggle = True
    End If
End Function

Private Function GetEventLong(ByVal Info As EventInfo, ByVal ParamName As String, ByVal ParamIndex As Long, ByRef ValueOut As Long) As Boolean
    On Error Resume Next

    Err.Clear
    ValueOut = CLng(Info.EventParameters(ParamName).Value)
    If Err.Number = 0 Then
        GetEventLong = True
        Exit Function
    End If

    Err.Clear
    ValueOut = CLng(Info.EventParameters(ParamIndex).Value)
    If Err.Number = 0 Then
        GetEventLong = True
        Exit Function
    End If

    ' Alcune versioni/controlli espongono la collection EventParameters con base 1.
    If ParamIndex = 0 Then
        Err.Clear
        ValueOut = CLng(Info.EventParameters(1).Value)
        If Err.Number = 0 Then GetEventLong = True
    End If
End Function

Private Sub SetEventLong(ByVal Info As EventInfo, ByVal ParamName As String, ByVal ParamIndex As Long, ByVal NewValue As Long)
    On Error Resume Next

    Err.Clear
    Info.EventParameters(ParamName).Value = NewValue
    If Err.Number = 0 Then Exit Sub

    Err.Clear
    Info.EventParameters(ParamIndex).Value = NewValue
    If Err.Number = 0 Then Exit Sub

    If ParamIndex = 0 Then
        Err.Clear
        Info.EventParameters(1).Value = NewValue
    End If
End Sub

Private Sub SetupGrid()
    Dim c As Long
    Dim keyCol As Long

    If mGrid Is Nothing Then Exit Sub
    If mOwner Is Nothing Then Exit Sub

    keyCol = mOwner.GridKeyColumn

    With mGrid
        .Rows = 2
        .Cols = keyCol + 1
        .FixedRows = 1
        .FixedCols = 0

        For c = 0 To keyCol - 1
            .TextMatrix(0, c) = mOwner.GridColumnHeader(c)
            .ColWidth(c) = mOwner.GridColumnWidth(c)
        Next

        .TextMatrix(0, keyCol) = "Key"
        .ColWidth(keyCol) = 0

        ' Valori compatibili MSFlexGrid/VBFlexGrid:
        ' 1 = selezione per riga, 1 = ridimensionamento colonne.
        .SelectionMode = 1
        .AllowUserResizing = 1
    End With
End Sub

Private Sub RenderGrid()
    Dim rows As Collection
    Dim it As cMGCItem
    Dim r As Long
    Dim c As Long
    Dim keyCol As Long

    If mOwner Is Nothing Then Exit Sub
    If mGrid Is Nothing Then Exit Sub

    Set rows = mOwner.VisibleItems
    keyCol = mOwner.GridKeyColumn

    With mGrid
        If rows.Count = 0 Then
            .Rows = 2
            ClearRow 1, keyCol
            If keyCol >= 1 Then
                .TextMatrix(1, 1) = "Nessun elemento"
            Else
                .TextMatrix(1, 0) = "Nessun elemento"
            End If
            Exit Sub
        End If

        .Rows = rows.Count + 1

        For r = 1 To rows.Count
            Set it = rows(r)

            For c = 0 To keyCol - 1
                .TextMatrix(r, c) = mOwner.GridCellText(it, c)
            Next

            .TextMatrix(r, keyCol) = it.Key
        Next
    End With
End Sub

Private Sub RenderGridKeepPosition()
    Dim oldRow As Long
    Dim oldCol As Long

    On Error Resume Next
    oldRow = mGrid.Row
    oldCol = mGrid.Col
    On Error GoTo 0

    RenderGrid

    On Error Resume Next
    If oldRow >= 1 And oldRow <= mGrid.Rows - 1 Then mGrid.Row = oldRow
    If oldCol >= 0 And oldCol <= mGrid.Cols - 1 Then mGrid.Col = oldCol
    mGridExt.SetFocus
    mGrid.SetFocus
    On Error GoTo 0
End Sub

Private Sub ClearRow(ByVal RowIndex As Long, ByVal LastCol As Long)
    Dim c As Long

    For c = 0 To LastCol
        mGrid.TextMatrix(RowIndex, c) = ""
    Next
End Sub

Private Function ActiveControlName() As String
    On Error Resume Next
    ActiveControlName = UCase$(Me.ActiveControl.Name)
    On Error GoTo 0
End Function
