VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmCalculoSubsidio 
   Caption         =   "Calculo de Subsidios"
   ClientHeight    =   6750
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   15000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6750
   ScaleWidth      =   15000
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox fraObs 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2195
      Left            =   4680
      ScaleHeight     =   2160
      ScaleWidth      =   3465
      TabIndex        =   21
      Top             =   2040
      Visible         =   0   'False
      Width           =   3495
      Begin VB.TextBox txtObs 
         Height          =   585
         Left            =   120
         MaxLength       =   100
         TabIndex        =   24
         Top             =   720
         Width           =   3195
      End
      Begin FunctionsButtons.FunctButt FunctObs 
         Height          =   480
         Left            =   480
         TabIndex        =   22
         Top             =   1560
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   847
         Custom          =   $"FrmCalculoSubsidio.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   450
         ControlSeparator=   110
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Observacion :"
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   450
         Width           =   990
      End
      Begin VB.Line Line4 
         X1              =   120
         X2              =   3360
         Y1              =   1440
         Y2              =   1440
      End
      Begin VB.Line Line3 
         BorderColor     =   &H80000006&
         X1              =   0
         X2              =   3480
         Y1              =   300
         Y2              =   300
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "OBSERVACION"
         Height          =   195
         Left            =   1080
         TabIndex        =   23
         Top             =   60
         Width           =   1155
      End
   End
   Begin VB.PictureBox fraProcesar 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2195
      Left            =   10920
      ScaleHeight     =   2160
      ScaleWidth      =   3465
      TabIndex        =   17
      Top             =   2520
      Visible         =   0   'False
      Width           =   3495
      Begin FunctionsButtons.FunctButt FunctPeriodo 
         Height          =   480
         Left            =   480
         TabIndex        =   18
         Top             =   1560
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   847
         Custom          =   $"FrmCalculoSubsidio.frx":0097
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   450
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   405
         Left            =   1050
         TabIndex        =   19
         Top             =   650
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   714
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MMM yyyy"
         Format          =   82968579
         CurrentDate     =   39442
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "PERIODO PLANILLA"
         Height          =   195
         Left            =   960
         TabIndex        =   20
         Top             =   60
         Width           =   1530
      End
      Begin VB.Line Line2 
         BorderColor     =   &H80000006&
         X1              =   0
         X2              =   3480
         Y1              =   300
         Y2              =   300
      End
      Begin VB.Line Line1 
         X1              =   120
         X2              =   3360
         Y1              =   1440
         Y2              =   1440
      End
   End
   Begin VB.Frame fraBuscar 
      Height          =   1155
      Left            =   30
      TabIndex        =   3
      Top             =   -15
      Width           =   14775
      Begin VB.OptionButton optBuscar 
         Caption         =   "Periodo Planilla :"
         Height          =   255
         Index           =   3
         Left            =   10080
         TabIndex        =   15
         Top             =   720
         Width           =   1635
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   8100
         MaxLength       =   1
         TabIndex        =   2
         Top             =   270
         Width           =   420
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   285
         Left            =   1670
         MaxLength       =   4
         TabIndex        =   5
         Top             =   700
         Width           =   780
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2460
         TabIndex        =   6
         Top             =   700
         Width           =   3165
      End
      Begin VB.OptionButton optBuscar 
         Caption         =   "Trabajador :"
         Height          =   255
         Index           =   1
         Left            =   200
         TabIndex        =   10
         Top             =   725
         Width           =   1155
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         Height          =   745
         Left            =   13320
         TabIndex        =   8
         Top             =   260
         Width           =   1335
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2460
         TabIndex        =   1
         Top             =   270
         Width           =   3165
      End
      Begin VB.TextBox TxtCod_Fabrica 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1670
         MaxLength       =   3
         TabIndex        =   0
         Top             =   270
         Width           =   780
      End
      Begin VB.TextBox TxtDes_Tip_Trabajador 
         Height          =   285
         Left            =   8545
         TabIndex        =   4
         Top             =   270
         Width           =   3225
      End
      Begin VB.OptionButton optBuscar 
         Caption         =   "Periodo Subsidio :"
         Height          =   255
         Index           =   2
         Left            =   6360
         TabIndex        =   9
         Top             =   725
         Width           =   1635
      End
      Begin MSComCtl2.DTPicker dtpPerSub 
         Height          =   315
         Left            =   8100
         TabIndex        =   7
         Top             =   705
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         CustomFormat    =   "MMM yyyy"
         Format          =   82968579
         CurrentDate     =   39442
      End
      Begin MSComCtl2.DTPicker dtpPerPla 
         Height          =   315
         Left            =   11760
         TabIndex        =   16
         Top             =   705
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         CustomFormat    =   "MMM yyyy"
         Format          =   82968579
         CurrentDate     =   39442
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica :"
         Height          =   195
         Left            =   200
         TabIndex        =   12
         Top             =   280
         Width           =   615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador :"
         Height          =   195
         Left            =   6390
         TabIndex        =   11
         Top             =   285
         Width           =   1215
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4785
      Left            =   30
      TabIndex        =   13
      Top             =   1200
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   8440
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmCalculoSubsidio.frx":012E
      Column(2)       =   "FrmCalculoSubsidio.frx":01F6
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmCalculoSubsidio.frx":029A
      FormatStyle(2)  =   "FrmCalculoSubsidio.frx":03D2
      FormatStyle(3)  =   "FrmCalculoSubsidio.frx":0482
      FormatStyle(4)  =   "FrmCalculoSubsidio.frx":0536
      FormatStyle(5)  =   "FrmCalculoSubsidio.frx":060E
      FormatStyle(6)  =   "FrmCalculoSubsidio.frx":06C6
      ImageCount      =   0
      PrinterProperties=   "FrmCalculoSubsidio.frx":07A6
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   1020
      TabIndex        =   14
      Top             =   6040
      Width           =   12600
      _ExtentX        =   22225
      _ExtentY        =   1111
      Custom          =   $"FrmCalculoSubsidio.frx":097E
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1220
      ControlHeigth   =   600
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   12600
      Top             =   120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmCalculoSubsidio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, Descripcion As String

Private Sub cmdBuscar_Click()
    Call Buscar
End Sub

Public Sub Buscar()
    On Error GoTo Fin
    Dim strSQL As String
    If Not IngresoFabrica Then Exit Sub
    If Not IngresoTipoTrabajador Then Exit Sub
    
    strSQL = "exec RH_Consulta_Calculo_Subsidio_Trabajador '" & TxtCod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "',"

    If optBuscar(1).Value Then
        If Len(Trim(TxtCod_Trabajador.Text)) = 0 Then
            Call MsgBox("No se ingreso Trabajador. ¡Vefifique..!", vbOKOnly + vbInformation, "Liquidaciones")
            TxtCod_Trabajador.SetFocus
            Exit Sub
        End If
        strSQL = strSQL + "'" & TxtCod_Trabajador.Text & "','','',1"
    ElseIf optBuscar(2).Value Then
        strSQL = strSQL + "'','" & Format(dtpPerSub.Year, "0000") & "','" & Format(dtpPerSub.Month, "00") & "',2"
    ElseIf optBuscar(3).Value Then
        strSQL = strSQL + "'','" & Format(dtpPerPla.Year, "0000") & "','" & Format(dtpPerPla.Month, "00") & "',3"
    Else
        Exit Sub
    End If

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

    GridEX1.Columns("COD_FABRICA").Width = 0
    GridEX1.Columns("FLG_STATUS").Width = 0

    
    GridEX1.Columns("Sel").Caption = "Sel."
    GridEX1.Columns("Sel").ColumnType = jgexCheckBox
    GridEX1.Columns("Sel").Visible = True
    GridEX1.Columns("Sel").EditType = jgexEditCheckBox
    GridEX1.Columns("Sel").Width = 500
    GridEX1.Columns("Sel").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("NUM_REGISTRO").Width = 700
    GridEX1.Columns("NUM_REGISTRO").Caption = "Nª Reg."
    GridEX1.Columns("NUM_REGISTRO").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("NUM_REGISTRO").TextAlignment = jgexAlignCenter

    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("Codigo").TextAlignment = jgexAlignCenter

    GridEX1.Columns("Nombre_Trabajador").Width = 2000
    GridEX1.Columns("Nombre_Trabajador").Caption = "Apellidos y Nombres"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("DES_SUBSIDIO").Width = 1850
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
    
    GridEX1.Columns("IMP_NETO").Width = 950
    GridEX1.Columns("IMP_NETO").Caption = "Imp. Neto"
    GridEX1.Columns("IMP_NETO").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("IMP_NETO").TextAlignment = jgexAlignRight
    GridEX1.Columns("IMP_NETO").Format = "#,##0.00"
    
    GridEX1.Columns("DES_STATUS").Width = 1200
    GridEX1.Columns("DES_STATUS").Caption = "Status"
    GridEX1.Columns("DES_STATUS").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("DES_STATUS").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("FEC_PROCESO").Width = 1100
    GridEX1.Columns("FEC_PROCESO").Caption = "Fec.Calculo"
    GridEX1.Columns("FEC_PROCESO").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("FEC_PROCESO").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("OBSERVACIONES").Width = 2500
    GridEX1.Columns("OBSERVACIONES").Caption = "Observaciones"
    GridEX1.Columns("OBSERVACIONES").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("OBSERVACIONES").TextAlignment = jgexAlignLeft
    
    GridEX1.Columns("ANO_PLANILLA").Width = 1000
    GridEX1.Columns("ANO_PLANILLA").Caption = "Ano Plan."
    GridEX1.Columns("ANO_PLANILLA").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("ANO_PLANILLA").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("MES_PLANILLA").Width = 1000
    GridEX1.Columns("MES_PLANILLA").Caption = "Mes Plan."
    GridEX1.Columns("MES_PLANILLA").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("MES_PLANILLA").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("PLANILLA_APLICADA").Width = 900
    GridEX1.Columns("PLANILLA_APLICADA").Caption = "Plan.Aplic."
    GridEX1.Columns("PLANILLA_APLICADA").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("PLANILLA_APLICADA").TextAlignment = jgexAlignCenter
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

    FunctButt1.FunctionsUser = sSeguridad

    dtpPerSub = Date
    dtpPerPla = Date
    dtpPeriodo = Date
    optBuscar(2).Value = True
    
    fraProcesar.Left = 5640
    fraProcesar.Top = 2160
    fraProcesar.Width = 3495
    fraProcesar.Height = 2195
    
    fraObs.Left = fraProcesar.Left
    fraObs.Top = fraProcesar.Top
    fraObs.Width = fraProcesar.Width
    fraObs.Height = fraProcesar.Height
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim strSQL  As String
    Select Case ActionName
    Case "ADDMASIVO"
        If Not IngresoFabrica Then Exit Sub
        If Not IngresoTipoTrabajador Then Exit Sub
        Dim oFrmAdicionar As New frmAdicionarMasivoSubsidio
        Set oFrmAdicionar.oParent = Me
        oFrmAdicionar.Cod_Fabrica = TxtCod_Fabrica.Text
        oFrmAdicionar.Tip_Trabajador = TxtTip_Trabajador.Text
        oFrmAdicionar.Show vbModal
    Case "PROCESAR"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
            Exit Sub
        End If
        fraProcesar.Visible = True
        dtpPeriodo.Value = Date
        dtpPeriodo.SetFocus
    Case "REVERTIR"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
            Exit Sub
        End If
        Call Revertir
    Case "VERDETALLE"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
            Exit Sub
        End If
        If Not IngresoFabrica Then Exit Sub
        If Not IngresoTipoTrabajador Then Exit Sub
        Dim oFrmCalculoSubsidioDetalle As New FrmCalculoSubsidioDetalle
        
        oFrmCalculoSubsidioDetalle.Num_Registro = GridEX1.Value(GridEX1.Columns("Num_Registro").Index)
        oFrmCalculoSubsidioDetalle.Tip_Planilla = Mid(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1, 1)
        oFrmCalculoSubsidioDetalle.Cod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
        oFrmCalculoSubsidioDetalle.Tip_Trabajador = Mid(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1, 1)
        oFrmCalculoSubsidioDetalle.Cod_Trabajador = Mid(GridEX1.Value(GridEX1.Columns("Codigo").Index), 3, 4)
        oFrmCalculoSubsidioDetalle.Nom_Trabajador = GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        oFrmCalculoSubsidioDetalle.Mostrar
        oFrmCalculoSubsidioDetalle.Show vbModal
    Case "IMPRIMIR"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
            Exit Sub
        End If
        Call ReporteLista
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
            Exit Sub
        End If
        Call Eliminar
    Case "OBSERVACION"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
            Exit Sub
        End If
        txtObs.Text = Trim(GridEX1.Value(GridEX1.Columns("Observaciones").Index))
        fraObs.Visible = True
        txtObs.SetFocus
    Case "LISTA"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
            Exit Sub
        End If
        Call MarcarLista
    Case "RELISTA"
        If GridEX1.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, Me.Caption)
            Exit Sub
        End If
        Call RevertirMarcaLista
    Case "SALIR"
        Unload Me
    End Select
End Sub

Sub ReporteLista()

Dim oo As Object
Dim men As String

On Error GoTo ErrorImpresion
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptListaSubsidio.xlt"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
Private Sub Eliminar()
    Dim iCol As Long
    Dim NroReg As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbInformation + vbYesNo, Me.Caption) = vbYes Then
        GridEX1.Row = 1
        For i = 1 To GridEX1.RowCount
            If GridEX1.Value(GridEX1.Columns("Sel").Index) <> "0" And GridEX1.Value(GridEX1.Columns("Flg_Status").Index) = "P" Then
                NroReg = NroReg + CStr(GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)) + ","
            End If
            GridEX1.MoveNext
        Next
        
        If Len(Trim(NroReg)) = 0 Then
            Call MsgBox("No selecciono ningun registro con status Por Calcular", vbInformation, Me.Caption)
            Exit Sub
        End If
        
        GridEX1.Row = 1
        strSQL = "EXEC RH_Eliminar_Calculo_Subsidio_Trabajador '" & TxtCod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & NroReg & "'"
        
        Call ExecuteSQL(cCONNECT, strSQL)
        MsgBox "Proceso Culminó Satisfactoriamente", vbInformation, Me.Caption
        Buscar
    End If
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub
Private Sub MarcarLista()
    Dim iCol As Long
    Dim NroReg As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("¿Esta seguro que desea Marcar Como Lista los registros seleccionados?", vbInformation + vbYesNo, Me.Caption) = vbYes Then
        GridEX1.Row = 1
        For i = 1 To GridEX1.RowCount
            If GridEX1.Value(GridEX1.Columns("Sel").Index) <> "0" And GridEX1.Value(GridEX1.Columns("Flg_Status").Index) = "C" Then
                NroReg = NroReg + CStr(GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)) + ","
            End If
            GridEX1.MoveNext
        Next
        
        If Len(Trim(NroReg)) = 0 Then
            Call MsgBox("No selecciono ningun registro con status Calculado", vbInformation, Me.Caption)
            Exit Sub
        End If
        
        GridEX1.Row = 1
        strSQL = "EXEC RH_Marcar_Lista_Calculo_Subsidio_Trabajador '" & TxtCod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & NroReg & "','" & vusu & "'"
        
        Call ExecuteSQL(cCONNECT, strSQL)
        MsgBox "Proceso Culminó Satisfactoriamente", vbInformation, Me.Caption
        Buscar
    End If
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub
Private Sub RevertirMarcaLista()
    Dim iCol As Long
    Dim NroReg As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("¿Esta seguro que desea Revertir Marcar Como Lista los registros seleccionados?", vbInformation + vbYesNo, Me.Caption) = vbYes Then
        GridEX1.Row = 1
        For i = 1 To GridEX1.RowCount
            If GridEX1.Value(GridEX1.Columns("Sel").Index) <> "0" And GridEX1.Value(GridEX1.Columns("Flg_Status").Index) = "X" Then
                NroReg = NroReg + CStr(GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)) + ","
            End If
            GridEX1.MoveNext
        Next
        
        If Len(Trim(NroReg)) = 0 Then
            Call MsgBox("No selecciono ningun registro con Status LISTA", vbInformation, Me.Caption)
            Exit Sub
        End If
        
        GridEX1.Row = 1
        strSQL = "EXEC RH_Revertir_Marca_Lista_Calculo_Subsidio_Trabajador '" & TxtCod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & NroReg & "','" & vusu & "'"
        
        Call ExecuteSQL(cCONNECT, strSQL)
        MsgBox "Proceso Culminó Satisfactoriamente", vbInformation, Me.Caption
        Buscar
    End If
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub
Private Sub Revertir()
    Dim iCol As Long
    Dim NroReg As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("¿Esta seguro que desea revertir los registros seleccionados?", vbInformation + vbYesNo, Me.Caption) = vbYes Then
        GridEX1.Row = 1
        For i = 1 To GridEX1.RowCount
            If GridEX1.Value(GridEX1.Columns("Sel").Index) <> "0" And GridEX1.Value(GridEX1.Columns("Flg_Status").Index) = "C" Then
                NroReg = NroReg + CStr(GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)) + ","
            End If
            GridEX1.MoveNext
        Next
        
        If Len(Trim(NroReg)) = 0 Then
            Call MsgBox("No selecciono ningun registro con status Calculado", vbInformation, Me.Caption)
            Exit Sub
        End If
        
        GridEX1.Row = 1
        strSQL = "EXEC RH_Revierte_Calculo_Subsidio_Trabajador '" & TxtCod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & NroReg & "'"
        
        Call ExecuteSQL(cCONNECT, strSQL)
        MsgBox "Proceso Culminó Satisfactoriamente", vbInformation, Me.Caption
        Buscar
    End If
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub
Private Sub FunctPeriodo_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ACEPTAR"
        Call Procesar
        fraProcesar.Visible = False
    Case "CANCELAR"
        fraProcesar.Visible = False
    End Select
End Sub

Private Sub Procesar()
    Dim iCol As Long
    Dim NroReg As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("Esta seguro que desea procesar", vbInformation + vbYesNo, Me.Caption) = vbYes Then
        GridEX1.Row = 1

        For i = 1 To GridEX1.RowCount
            If GridEX1.Value(GridEX1.Columns("Sel").Index) <> "0" And GridEX1.Value(GridEX1.Columns("Flg_Status").Index) = "P" Then
                NroReg = NroReg + CStr(GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)) + ","
            End If
            GridEX1.MoveNext
        Next
        If Len(Trim(NroReg)) = 0 Then
            Call MsgBox("No selecciono ningun registro con status Por Calcular", vbInformation, Me.Caption)
            Exit Sub
        End If

        GridEX1.Row = 1
        strSQL = "RH_Genera_Calculo_Subsidio_Trabajador '" & TxtCod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & NroReg & "','" & Format(dtpPeriodo, "yyyy") & "','" & Format(dtpPeriodo, "mm") & "','" & vusu & "'"
        Call ExecuteSQL(cCONNECT, strSQL)
        MsgBox "Proceso Culminó Satisfactoriamente", vbInformation, Me.Caption
        fraProcesar.Visible = False
        Buscar
    End If
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctObs_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ACEPTAR"
        Call Actualizar_Observacion
        fraObs.Visible = False
    Case "CANCELAR"
        fraObs.Visible = False
    End Select
End Sub

Private Sub Actualizar_Observacion()
    Dim iCol As Long
    Dim NroReg As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("¿Esta seguro que desea Actualizar la Observacion de los registros seleccionados?", vbInformation + vbYesNo, Me.Caption) = vbYes Then
        GridEX1.Row = 1
        For i = 1 To GridEX1.RowCount
            If GridEX1.Value(GridEX1.Columns("Sel").Index) <> "0" Then
                NroReg = NroReg + CStr(GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)) + ","
            End If
            GridEX1.MoveNext
        Next
        
        If Len(Trim(NroReg)) = 0 Then
            Call MsgBox("No selecciono ningun registro", vbInformation, Me.Caption)
            Exit Sub
        End If
        
        GridEX1.Row = 1
        strSQL = "RH_Act_Observacion_Calculo_Subsidio_Trabajador '" & TxtCod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & NroReg & "', '" & txtObs.Text & "'"
        
        Call ExecuteSQL(cCONNECT, strSQL)
        MsgBox "Proceso Culminó Satisfactoriamente", vbInformation, Me.Caption
        Buscar
    End If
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

Private Sub optBuscar_Click(Index As Integer)

    TxtCod_Trabajador.Text = ""
    TxtNom_Trabajador.Text = ""
        
    TxtCod_Trabajador.Enabled = False
    TxtNom_Trabajador.Enabled = False
    
    dtpPerSub.Enabled = False
    dtpPerPla.Enabled = False
        
    If Index = 1 Then
        TxtCod_Trabajador.Enabled = True
        TxtNom_Trabajador.Enabled = True
    ElseIf Index = 2 Then
        dtpPerSub.Enabled = True
    Else
        dtpPerPla.Enabled = True
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If TxtCod_Fabrica.Text <> "" Then
            TxtTip_Trabajador.SetFocus
        Else
            TxtNom_Fabrica.SetFocus
        End If
    End If
End Sub
Private Sub BuscaFabrica(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA Where "
    TxtCod_Fabrica = Trim(TxtCod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = TxtCod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & TxtCod_Fabrica.Text & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica.Text & "%'"
    End Select

    TxtCod_Fabrica.Text = ""
    TxtNom_Fabrica.Text = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos

        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal

        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Fabrica.Text = rstAux!Cod_Fabrica
            TxtNom_Fabrica.Text = rstAux!Nom_Fabrica
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Not IngresoFabrica Then Exit Sub
        If Not IngresoTipoTrabajador Then Exit Sub
        BUSCATRABAJADOR 1
        If TxtCod_Trabajador.Text <> "" Then
            optBuscar(1).Value = True
            cmdBuscar.SetFocus
        Else
            TxtNom_Trabajador.SetFocus
        End If
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Not IngresoFabrica Then Exit Sub
        If Not IngresoTipoTrabajador Then Exit Sub
        BUSCATRABAJADOR 2
        If TxtNom_Trabajador.Text <> "" Then
            optBuscar(1).Value = True
            cmdBuscar.SetFocus
        End If
    End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 2
        If TxtNom_Fabrica.Text <> "" Then
            TxtTip_Trabajador.SetFocus
        Else

        End If
    End If
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaTipoTrabajador 1
        If TxtTip_Trabajador.Text <> "" Then
            cmdBuscar.SetFocus
        Else
            TxtDes_Tip_Trabajador.SetFocus
        End If
        '    Else
        '        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub
Private Sub TxtDes_Tip_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaTipoTrabajador 2
        If TxtDes_Tip_Trabajador.Text <> "" Then
            cmdBuscar.SetFocus
        Else
            'TxtDes_Tip_Trabajador.SetFocus
        End If
        '    Else
        '        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub BuscaTipoTrabajador(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    strSQL = "Select Tip_Trabajador as Codigo, Des_Trabajador as Nombre From TG_TipOpe Where "
    TxtTip_Trabajador.Text = Trim(TxtTip_Trabajador.Text)
    TxtDes_Tip_Trabajador.Text = Trim(TxtDes_Tip_Trabajador.Text)
    Select Case Opcion
    Case 1: strSQL = strSQL & " Tip_Trabajador like '%" & TxtTip_Trabajador.Text & "%'"
    Case 2: strSQL = strSQL & " Des_Trabajador like '%" & TxtDes_Tip_Trabajador.Text & "%'"
    End Select

    TxtTip_Trabajador.Text = ""
    TxtDes_Tip_Trabajador.Text = ""

    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos

        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
            .DGridLista.Columns(1).Width = 1000
            .DGridLista.Columns(2).Width = 5000
            .Show vbModal
        End If

        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtTip_Trabajador.Text = rstAux!Codigo
            TxtDes_Tip_Trabajador.Text = rstAux!Nombre
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
Private Function IngresoFabrica() As Boolean
    Dim blnFlag As Boolean

    If Len(Trim(TxtCod_Fabrica.Text)) = 0 Then
        Call MsgBox("No se ingreso Codigo de Fabrica. ¡Vefifique..!", vbOKOnly + vbInformation, "Liquidaciones")
        TxtCod_Fabrica.SetFocus
        blnFlag = False
    Else
        blnFlag = True
    End If
    IngresoFabrica = blnFlag
End Function

Private Function IngresoTipoTrabajador() As Boolean
    Dim blnFlag As Boolean

    If Len(Trim(TxtTip_Trabajador.Text)) = 0 Then
        Call MsgBox("No se ingreso Tipo de Trabajador. ¡Vefifique..!", vbOKOnly + vbInformation, "Liquidaciones")
        TxtTip_Trabajador.SetFocus
        blnFlag = False
    Else
        blnFlag = True
    End If
    IngresoTipoTrabajador = blnFlag
End Function
Private Sub BUSCATRABAJADOR(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    strSQL = "Select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTrim(RTrim(apellido_paterno))  +  ' ' +  LTrim(RTrim(apellido_materno)) + ' ' + LTrim(RTrim(Nombre_trabajador))) as Nombre from TG_OPERARIO Where tip_trabajador ='" & TxtTip_Trabajador.Text & "' AND cod_fabrica='" & TxtCod_Fabrica.Text & "'"
    TxtCod_Trabajador.Text = Trim(TxtCod_Trabajador.Text)
    TxtNom_Trabajador.Text = Trim(TxtNom_Trabajador.Text)
    sField = TxtCod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & " And cod_trabajador like '%" & TxtCod_Trabajador.Text & "%'"
    Case 2: strSQL = strSQL & " And (LTrim(RTrim(apellido_paterno))  +  ' ' +  LTrim(RTrim(apellido_materno)) + ' ' + LTrim(RTrim(Nombre_trabajador))) like '%" & Trim(TxtNom_Trabajador.Text) & "%'"
    End Select

    TxtCod_Trabajador.Text = ""
    TxtNom_Trabajador.Text = ""

    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos

        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 0 Then
            .DGridLista.Columns(1).Width = 500
            .DGridLista.Columns(2).Width = 1000
            .DGridLista.Columns(3).Width = 5000
            .Show vbModal
        End If

        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Trabajador.Text = rstAux!Codigo
            TxtNom_Trabajador.Text = rstAux!Nombre
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

