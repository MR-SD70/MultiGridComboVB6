VERSION 5.00
Begin VB.Form frmTest 
   Caption         =   "Demo MultiGridCombo"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   6000
   StartUpPosition =   3  'Windows Default
   Begin MultiGridComboDemo.ucMultiGridCombo ucMultiGridCombo1 
      Height          =   315
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   4200
      _ExtentX        =   7408
      _ExtentY        =   556
   End
   Begin VB.Label lblInfo 
      Caption         =   "Selezionati:"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   1080
      Width           =   5400
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    With ucMultiGridCombo1
        .DropDownHeight = 3600
        .DropDownWidth = 8600
        .TextSeparator = "; "

        ' Modalita apertura piu comoda: niente freccia, click sul testo e tastiera.
        .ShowDropButton = True
        .DropDownOnTextClick = False
        .DropDownOnKeyboard = True
        .DropDownOnFocus = False

        .Clear
        .ClearColumns

        .AddColumn "Elemento", 2600
        .AddColumn "Tipo", 1100
        .AddColumn "Codice", 1100
        .AddColumn "Note", 2400
        .AddColumn "Attivo", 900

        .TreeColumn = 1
        .DisplayTextColumn = 1
        .ValueColumn = 3

        .AddRow "EU", "", False, True, "Europe", "Area", "EU", "Nodo padre", "Si"
        .AddRow "IT", "EU", True, True, "Italy", "Stato", "ITA", "Selezione iniziale", "Si"
        .AddRow "FR", "EU", False, True, "France", "Stato", "FRA", "", "Si"
        .AddRow "DE", "EU", False, True, "Germany", "Stato", "DEU", "", "Si"

        .AddRow "IT-N", "IT", False, True, "Nord Italia", "Zona", "NORD", "", "Si"
        .AddRow "IT-S", "IT", False, True, "Sud Italia", "Zona", "SUD", "", "Si"

        .AddRow "NA", "", False, True, "Nord America", "Area", "NA", "Nodo padre", "Si"
        .AddRow "US", "NA", False, True, "Stati Uniti", "Stato", "USA", "", "Si"
        .AddRow "CA", "NA", False, True, "Canada", "Stato", "CAN", "", "Si"
    End With
End Sub

Private Sub ucMultiGridCombo1_SelectionChanged(ByVal DisplayText As String, ByVal SelectedKeys As String, ByVal SelectedValues As String)
    lblInfo.Caption = "Selezionati: " & SelectedKeys & "  -  " & SelectedValues & "  -  " & DisplayText
End Sub
