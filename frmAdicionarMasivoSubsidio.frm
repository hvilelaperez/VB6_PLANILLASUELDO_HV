VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmAdicionarMasivoSubsidio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Adicionar en Masivo - Subsidio"
   ClientHeight    =   6105
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12225
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6105
   ScaleWidth      =   12225
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraBuscar 
      Height          =   645
      Left            =   30
      TabIndex        =   2
      Top             =   0
      Width           =   12155
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   10320
         TabIndex        =   3
         Top             =   180
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker dtpFecSubsidioFin 
         Height          =   315
         Left            =   3825
         TabIndex        =   4
         Top             =   210
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         _Version        =   393216
         Format          =   82968577
         CurrentDate     =   39339
      End
      Begin MSComCtl2.DTPicker dtpFecSubsidioIni 
         Height          =   315
         Left            =   1740
         TabIndex        =   5
         Top             =   210
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         _Version        =   393216
         Format          =   82968577
         CurrentDate     =   39339
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha de Subsidio :"
         Height          =   225
         Left            =   90
         TabIndex        =   6
         Top             =   240
         Width           =   1515
      End
   End
   Begin VB.CheckBox chkSeleccionar 
      Caption         =   "Seleccionar/Deseleccionar todos"
      Height          =   285
      Left            =   60
      TabIndex        =   1
      Top             =   5490
      Width           =   2745
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4680
      TabIndex        =   0
      Top             =   5490
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmAdicionarMasivoSubsidio.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4725
      Left            =   30
      TabIndex        =   7
      Top             =   690
      Width           =   12155
      _ExtentX        =   21431
      _ExtentY        =   8334
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      FormatStylesCount=   10
      FormatStyle(1)  =   "frmAdicionarMasivoSubsidio.frx":0093
      FormatStyle(2)  =   "frmAdicionarMasivoSubsidio.frx":01CB
      FormatStyle(3)  =   "frmAdicionarMasivoSubsidio.frx":027B
      FormatStyle(4)  =   "frmAdicionarMasivoSubsidio.frx":032F
      FormatStyle(5)  =   "frmAdicionarMasivoSubsidio.frx":0407
      FormatStyle(6)  =   "frmAdicionarMasivoSubsidio.frx":04BF
      FormatStyle(7)  =   "frmAdicionarMasivoSubsidio.frx":059F
      FormatStyle(8)  =   "frmAdicionarMasivoSubsidio.frx":05BF
      FormatStyle(9)  =   "frmAdicionarMasivoSubsidio.frx":060B
      FormatStyle(10) =   "frmAdicionarMasivoSubsidio.frx":0697
      ImageCount      =   0
      PrinterProperties=   "frmAdicionarMasivoSubsidio.frx":06E3
   End
End
Attribute VB_Name = "frmAdicionarMasivoSubsidio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public oParent As Object
Public Cod_Fabrica As String
Public Tip_Trabajador As String

Private Sub Form_Load()
    dtpFecSubsidioIni.Value = DateAdd("d", -1, Date)
    dtpFecSubsidioFin.Value = Date
End Sub

Private Sub dtpFecSubsidioIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        dtpFecCeseFin.SetFocus
    End If
End Sub

Private Sub dtpFecSubsidioFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub cmdBuscar_Click()
    On Error GoTo Fin
    Dim strSQL As String

    If dtpFecSubsidioIni.Value > dtpFecSubsidioFin.Value Then
        Call MsgBox("Rango de Fecha invalido. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
        dtpFecSubsidioIni.SetFocus
        Exit Sub
    ElseIf dtpFecSubsidioIni.Value > dtpFecSubsidioFin.Value Then
        Call MsgBox("Rango de Fecha invalido. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
        dtpFecSubsidioIni.SetFocus
        Exit Sub
    ElseIf DateDiff("d", dtpFecSubsidioIni.Value, dtpFecSubsidioFin.Value) > 90 Then
        Call MsgBox("Rango de Fecha no puede ser mayor a 90 dias. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
        dtpFecSubsidioFin.SetFocus
        Exit Sub
    End If
    
    strSQL = "RH_Muestra_Trabajadores_Pendiente_Calculo_Subsidio '" & Cod_Fabrica & "','" & Tip_Trabajador & "', '" & dtpFecSubsidioIni.Value & "','" & dtpFecSubsidioFin.Value & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("COD_FABRICA").Width = 0
    GridEX1.Columns("TIP_TRABAJADOR").Width = 0
    GridEX1.Columns("COD_TRABAJADOR").Width = 0
    GridEX1.Columns("SEC_SUBSIDIO").Width = 0
    GridEX1.Columns("TIP_SUBSIDIO").Width = 0
    
    chkSeleccionar.Value = False
    GridEX1.Columns("Sel").Caption = "Sel."
    GridEX1.Columns("Sel").ColumnType = jgexCheckBox
    GridEX1.Columns("Sel").Visible = True
    GridEX1.Columns("Sel").EditType = jgexEditCheckBox
    GridEX1.Columns("Sel").Width = 500
    GridEX1.Columns("Sel").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("Codigo").TextAlignment = jgexAlignCenter

    GridEX1.Columns("Nombre_Trabajador").Width = 2000
    GridEX1.Columns("Nombre_Trabajador").Caption = "Apellidos y Nombres"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("DES_SUBSIDIO").Width = 1800
    GridEX1.Columns("DES_SUBSIDIO").Caption = "Subsidio"
    GridEX1.Columns("DES_SUBSIDIO").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("FEC_INICIO_SUBSIDIO").Width = 1300
    GridEX1.Columns("FEC_INICIO_SUBSIDIO").Caption = "Fec.Ini.Subsidio"
    GridEX1.Columns("FEC_INICIO_SUBSIDIO").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("FEC_INICIO_SUBSIDIO").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("FEC_FIN_SUBSIDIO").Width = 1300
    GridEX1.Columns("FEC_FIN_SUBSIDIO").Caption = "Fec.Fin.Subsidio"
    GridEX1.Columns("FEC_FIN_SUBSIDIO").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("FEC_FIN_SUBSIDIO").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("ANO").Width = 550
    GridEX1.Columns("ANO").Caption = "Ano"
    GridEX1.Columns("ANO").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("ANO").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("MES").Width = 550
    GridEX1.Columns("MES").Caption = "Mes"
    GridEX1.Columns("MES").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("MES").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("DIAS").Width = 500
    GridEX1.Columns("DIAS").Caption = "Dias"
    GridEX1.Columns("DIAS").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("DIAS").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("PERIODO").Width = 2500
    GridEX1.Columns("PERIODO").Caption = "Periodo"
    GridEX1.Columns("PERIODO").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("PERIODO").TextAlignment = jgexAlignLeft

    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If GridEX1.Columns("Sel").Index = ColIndex Then
        Cancel = False
    Else
        Cancel = True
    End If
End Sub

Private Sub chkSeleccionar_Click()
    Dim iCol As Long
    GridEX1.Row = 1
    For i = 1 To GridEX1.RowCount
        GridEX1.Value(GridEX1.Columns("Sel").Index) = chkSeleccionar.Value
        GridEX1.MoveNext
    Next
    GridEX1.Row = 1
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "GRABAR"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registros. ¡Vefifique..!", vbOKOnly + vbInformation, "Liquidaciones")
            cmdBuscar.SetFocus
        Else
            Call Grabar
        End If
    Case "CANCELAR"
        Unload Me
    End Select
End Sub
Private Sub Grabar()
    Dim iCol As Long
    Dim CodigosTrabajadores As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("Esta seguro que desea grabar", vbInformation + vbYesNo, Me.Caption) = vbYes Then
        GridEX1.Row = 1
        For i = 1 To GridEX1.RowCount
            If GridEX1.Value(GridEX1.Columns("Sel").Index) <> "0" Then
                
                strSQL = "exec RH_Mant_Calculo_Subsidio '" & GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index) & "','" & GridEX1.Value(GridEX1.Columns("TIP_TRABAJADOR").Index) & "','" & GridEX1.Value(GridEX1.Columns("COD_TRABAJADOR").Index) & "'," & GridEX1.Value(GridEX1.Columns("SEC_SUBSIDIO").Index) & "," & _
                                                        "'" & GridEX1.Value(GridEX1.Columns("ANO").Index) & "','" & GridEX1.Value(GridEX1.Columns("MES").Index) & "'," & GridEX1.Value(GridEX1.Columns("DIAS").Index) & ",'" & GridEX1.Value(GridEX1.Columns("PERIODO").Index) & "','" & vusu & "'"
                Call ExecuteSQL(cCONNECT, strSQL)
 
            End If
            GridEX1.MoveNext
        Next
        GridEX1.Row = 1

        MsgBox "Proceso Culminó Satisfactoriamente", vbInformation, Me.Caption
        oParent.Buscar
        Unload Me
    End If
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



