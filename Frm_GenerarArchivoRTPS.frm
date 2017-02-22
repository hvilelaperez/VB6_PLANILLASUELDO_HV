VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_GenerarArchivoRTPS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Generación de Interfases de Planilla Electrónica"
   ClientHeight    =   10440
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8940
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10440
   ScaleWidth      =   8940
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   675
      Left            =   60
      TabIndex        =   6
      Top             =   0
      Width           =   8820
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1110
         MaxLength       =   3
         TabIndex        =   0
         Text            =   " "
         Top             =   225
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1830
         TabIndex        =   1
         Top             =   225
         Width           =   3705
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   330
         Left            =   6750
         TabIndex        =   2
         Top             =   210
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MMMMMMMM yyyy"
         Format          =   82378755
         CurrentDate     =   37887
      End
      Begin VB.Label Label1 
         Caption         =   "Mes /  Año"
         Height          =   255
         Left            =   5715
         TabIndex        =   8
         Top             =   255
         Width           =   945
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   75
         TabIndex        =   7
         Top             =   270
         Width           =   570
      End
   End
   Begin VB.Frame frArchivos 
      Caption         =   "Seleccionar las Estructuras Requeridas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9045
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   8700
      Begin VB.Frame fraTipoPlanilla 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   585
         Left            =   2370
         TabIndex        =   35
         Top             =   7300
         Width           =   5595
         Begin VB.TextBox Txt_Planilla 
            Height          =   285
            Left            =   1650
            TabIndex        =   37
            Top             =   210
            Width           =   3795
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   1110
            TabIndex        =   36
            Top             =   210
            Width           =   495
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla"
            Height          =   195
            Left            =   120
            TabIndex        =   38
            Top             =   270
            Width           =   855
         End
      End
      Begin VB.CheckBox chkPlanillaConsolidada 
         Caption         =   "Planilla Consolidada"
         Height          =   252
         Left            =   120
         TabIndex        =   34
         Top             =   7740
         Width           =   2055
      End
      Begin VB.CheckBox chkDatosEstable_ModFor 
         Caption         =   "Datos de Establecimientos - Modalidad Formativa"
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   30
         Top             =   3080
         Width           =   5052
      End
      Begin VB.CheckBox chkimpcalc 
         Caption         =   "Detalle de Impuestos Calculados."
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   180
         TabIndex        =   29
         Top             =   5730
         Width           =   7575
      End
      Begin VB.CheckBox chkValidacionTrabajador 
         Caption         =   "Trabajadores en ambas empresa."
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   180
         TabIndex        =   28
         Top             =   270
         Width           =   7575
      End
      Begin VB.TextBox txtCodTrabajadorFin 
         Height          =   285
         Left            =   5490
         TabIndex        =   26
         Text            =   "9999"
         Top             =   4635
         Width           =   1215
      End
      Begin VB.TextBox txtCodTrabajadorIni 
         Height          =   285
         Left            =   4020
         TabIndex        =   25
         Text            =   "0001"
         Top             =   4635
         Width           =   1215
      End
      Begin VB.CheckBox chkDatCompModFormativa 
         Caption         =   "Datos Complementarios de Mod. Formativa (9)"
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   24
         Top             =   1695
         Width           =   6375
      End
      Begin VB.CheckBox chkDatCompPens 
         Caption         =   "Datos Complementarios de Pensionistas (6) "
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   23
         Top             =   1335
         Width           =   6375
      End
      Begin VB.CheckBox chkRemuneracionPensionista 
         Caption         =   "Datos Detalle Remuneracion Pensionista (19)"
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   22
         Top             =   5010
         Width           =   5532
      End
      Begin VB.CheckBox chkRemuneracionModFormativa 
         Caption         =   "Datos Detalle Remuneracion Prest. Serv. Modalidad Formativa  (21) "
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   21
         Top             =   5370
         Width           =   5532
      End
      Begin VB.CheckBox chkDiasNoTrab 
         Caption         =   "Días NO Trabaj, y NO Subsidiados del Trabajador (16)"
         ForeColor       =   &H00008080&
         Height          =   255
         Left            =   180
         TabIndex        =   20
         Top             =   4305
         Width           =   4725
      End
      Begin VB.CheckBox Check3 
         Caption         =   "Datos de Suspención de Cuarta Categoria (8)"
         Height          =   252
         Left            =   150
         TabIndex        =   19
         Top             =   7100
         Width           =   4932
      End
      Begin VB.CheckBox chkDatosPersPrestServ4ta 
         Caption         =   "Datos Personales y Domiciliarios de Prest. Servicio 4ta Categoria (4)"
         Height          =   252
         Left            =   150
         TabIndex        =   18
         Top             =   6090
         Width           =   5175
      End
      Begin VB.CheckBox chkjornadalaboral 
         Caption         =   "Datos de la Jornada Laboral por Trabajador (14)"
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   17
         Top             =   3360
         Width           =   5532
      End
      Begin VB.CheckBox chkRemuneracionTrabajador 
         Caption         =   "Datos Detalle Remuneracion Trabajador (18) "
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   16
         Top             =   4650
         Width           =   3585
      End
      Begin VB.CheckBox chkEstLabTrabajador 
         Caption         =   "Datos de Establecimientos donde Labora el Trabajador (17)"
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   15
         Top             =   2760
         Width           =   5052
      End
      Begin VB.CheckBox chkDatosTrabajadorOtros 
         Caption         =   "Datos Personales y Domiciliarios de Trabaj. Pensionista, 4ta Categ. Mod.Formativa  (4)"
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   14
         Top             =   630
         Width           =   7575
      End
      Begin VB.CheckBox chkDatosPeriodo 
         Caption         =   "Periodos Laborales de Trabajadores Pensionistas y Mod. Formativa (11) "
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   13
         Top             =   2400
         Width           =   5775
      End
      Begin VB.CheckBox chkPresServ4ta 
         Caption         =   "Datos Complementarios del Prestador de Servicio - 4ta Categoria (7)"
         ForeColor       =   &H00008000&
         Height          =   252
         Left            =   150
         TabIndex        =   12
         Top             =   6450
         Width           =   6615
      End
      Begin VB.CheckBox chkComproPresServ4ta 
         Caption         =   "Comprobantes Prestadores de Servicio - Cuarta Categoria (20)"
         ForeColor       =   &H00008000&
         Height          =   252
         Left            =   150
         TabIndex        =   11
         Top             =   6810
         Width           =   4932
      End
      Begin VB.CheckBox chkDatosTrabajador 
         Caption         =   "Datos Complementarios de Trabajadores (5) "
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   10
         Top             =   975
         Width           =   6375
      End
      Begin VB.CheckBox chkderechohabiente 
         Caption         =   "Datos de los Derechohabientes (13)"
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   180
         TabIndex        =   9
         Top             =   2040
         Width           =   3045
      End
      Begin VB.CheckBox chkDiasSubTrabajador 
         Caption         =   "Días subsidiados y otros no laborados (15)"
         ForeColor       =   &H00008080&
         Height          =   255
         Left            =   180
         TabIndex        =   5
         Top             =   3705
         Width           =   3660
      End
      Begin MSComCtl2.DTPicker dtpFecFin 
         Height          =   375
         Left            =   7300
         TabIndex        =   32
         Top             =   3950
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   82378753
         CurrentDate     =   39667
      End
      Begin MSComCtl2.DTPicker dtpFecIni 
         Height          =   375
         Left            =   5880
         TabIndex        =   33
         Top             =   3950
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   82378753
         CurrentDate     =   39667
      End
      Begin VB.CheckBox chkDiasNoTrab_PorFecha 
         Caption         =   "Días NO Trabaj, y NO Subsidiados del Trabajador (16) por rango de fechas"
         ForeColor       =   &H00008080&
         Height          =   255
         Left            =   180
         TabIndex        =   31
         Top             =   4000
         Width           =   5925
      End
      Begin VB.Frame fraOpciones 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   585
         Left            =   2370
         TabIndex        =   39
         Top             =   7850
         Width           =   5595
         Begin VB.OptionButton optOpciones 
            Caption         =   "Solo Modalidad Formativa"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   2
            Left            =   3060
            TabIndex        =   42
            Top             =   270
            Width           =   2445
         End
         Begin VB.OptionButton optOpciones 
            Caption         =   "Solo Trabajadores"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   1
            Left            =   1140
            TabIndex        =   41
            Top             =   270
            Width           =   1905
         End
         Begin VB.OptionButton optOpciones 
            Caption         =   "Todos"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   0
            Left            =   180
            TabIndex        =   40
            Top             =   270
            Width           =   825
         End
      End
      Begin VB.Frame fraOpcionesReporte 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   585
         Left            =   2370
         TabIndex        =   43
         Top             =   8390
         Width           =   5595
         Begin VB.OptionButton optOpcionReporte 
            Caption         =   "Resumen"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   1
            Left            =   1650
            TabIndex        =   45
            Top             =   240
            Width           =   1395
         End
         Begin VB.OptionButton optOpcionReporte 
            Caption         =   "Detallado"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   0
            Left            =   180
            TabIndex        =   44
            Top             =   240
            Width           =   1395
         End
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   " - "
         Height          =   195
         Left            =   5295
         TabIndex        =   27
         Top             =   4200
         Width           =   135
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2100
      TabIndex        =   3
      Top             =   9810
      Width           =   4770
      _ExtentX        =   8414
      _ExtentY        =   900
      Custom          =   $"Frm_GenerarArchivoRTPS.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6630
      Top             =   10710
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_GenerarArchivoRTPS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo      As String, sfam1 As String, sfam2 As String
Public Descripcion As String


Private strSQL As String
Private iOpcion As Integer

Private Sub chkPlanillaConsolidada_Click()
   fraTipoPlanilla.Enabled = chkPlanillaConsolidada.Value
   fraOpciones.Enabled = chkPlanillaConsolidada.Value
   fraOpcionesReporte.Enabled = chkPlanillaConsolidada.Value
   If chkPlanillaConsolidada.Value = 1 Then Txt_Tipo.SetFocus
End Sub

Private Sub dtpAnoMes_Change()
 dtpFecIni.Value = CDate("01/" & Month(dtpAnoMes) & "/" & Year(dtpAnoMes))
 dtpFecFin.Value = dtpAnoMes
End Sub

Private Sub Form_Load()
    dtpAnoMes.Value = Date

    'dtpFecIni.Value = CDate("01/01/" & CStr(Year(Date)))
    dtpFecIni.Value = CDate("01/" & Month(Date) & "/" & Year(Date))
    dtpFecFin.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
   Select Case ActionName
    Case "GENERAR"
       
        If chkDatosTrabajadorOtros.Value = 1 Then
            GENERA_DATATOTROS
        End If
        
        If chkDatosTrabajador.Value = 1 Then
            GENERA_DATAT
        End If
        
        If Me.chkDatCompPens.Value = 1 Then
            GENERA_DATACOMPPENS
        End If
        
        If Me.chkDatCompModFormativa.Value = 1 Then
            GENERA_DATACOMPMODFORMATIVA
        End If
        
        If chkderechohabiente.Value = 1 Then
           GENERA_DATA1
        End If
        
        If Me.chkDatosPeriodo.Value = 1 Then
            GENERA_DATOSPERIODO
        End If
        
        If Me.chkEstLabTrabajador.Value = 1 Then
            GENERA_DATOSESTABLELABORATRAB
        End If
        
        If Me.chkDatosEstable_ModFor.Value = 1 Then
            GENERA_DATOSESTABLE_MODFOR
        End If
        
        
        If Me.chkjornadalaboral.Value = 1 Then
           GENERA_DATOSJORNADALABORAL
        End If
        
        If Me.chkRemuneracionTrabajador.Value = 1 Then
            GENERA_DATOSREMUNTRABA
        End If
        
        If Me.chkRemuneracionPensionista.Value = 1 Then
            GENERA_DATOSREMUNPENSI
        End If
        
        If Me.chkRemuneracionModFormativa.Value = 1 Then
            GENERA_DATOSREMUNMODFORM
        End If
        
        If chkDiasSubTrabajador.Value = 1 Then
            GENERA_DATA
        End If
        
        If chkDiasNoTrab.Value = 1 Then
            GENERA_DiasNoTrab
        End If
        
        If chkComproPresServ4ta.Value = 1 Then
            GENERA_DATACOMPROPRESSERV4
        End If
        
        If chkPresServ4ta.Value = 1 Then
            GENERA_DATOSPRESSERV4
        End If
        
        If Me.chkDatosPersPrestServ4ta.Value = 1 Then
            GENERA_DATOSPERSPRESTSERV4TA
        End If
        
        If chkDiasNoTrab_PorFecha.Value = 1 Then
            GENERA_DATOS_DIAS_NO_TRAB_PorFEC
        End If
        
        Call MsgBox("Se termino la generación de arhivos ", vbInformation, "Generacion RTPS")
        
    Case "IMPRIMIR"
        If chkValidacionTrabajador.Value = 1 Then
            ReporteValidacionTrabajador
        End If
        
        If chkDatosTrabajadorOtros.Value = 1 Then
            ReporteOtros
        End If
        
        If chkDatosTrabajador.Value = 1 Then
            ReporteT
        End If
        
        If chkDiasSubTrabajador.Value = 1 Then
            Reporte
        End If
        
        If chkDiasNoTrab.Value = 1 Then
            Reporte_DiasNoTrab
        End If
        
        If Me.chkDatCompModFormativa.Value = 1 Then
            REPORTE_COMPMODFORMATIVA
        End If
        
        If chkderechohabiente.Value = 1 Then
            Reporte1
        End If
        
        If chkComproPresServ4ta.Value = 1 Then
            REPORTE_DATACOMPROPRESSERV4
        End If
        
        If chkPresServ4ta.Value = 1 Then
            REPORTE_DATOSPRESSERV4
        End If
        
        If chkDatosPeriodo.Value = 1 Then
            REPORTE_DATOSPERIODO
        End If
        
        If Me.chkEstLabTrabajador.Value = 1 Then
            REPORTE_DATOSESTABLELABORATRAB
        End If
        
        If Me.chkRemuneracionTrabajador.Value = 1 Then
            REPORTE_DATOSREMUNTRABA
        End If
                
        If Me.chkRemuneracionPensionista.Value = 1 Then
            REPORTE_DATOSREMUNPENSI
        End If
                
        If Me.chkRemuneracionModFormativa.Value = 1 Then
            REPORTE_DATOSREMUNMODFORM
        End If
        
        If Me.chkjornadalaboral.Value = 1 Then
            REPORTE_JORNADATRABAJO
        End If
        
        If Me.chkDatosPersPrestServ4ta.Value = 1 Then
            REPORTE_DATOSPRESTSERV4TA
        End If
 
        If Me.chkDatCompPens.Value = 1 Then
            REPORTE_COMPPENSIONISTAS
        End If
        
        If Me.chkimpcalc.Value = 1 Then
            REPORTE_DATOSREMUNTRABA1
        End If
'
        If chkDatosEstable_ModFor.Value = 1 Then
            REPORTE_EST_MOD_FOR
        End If
        
 
        If chkDiasNoTrab_PorFecha.Value = 1 Then
            REPORTE_DIAS_NO_TRAB_PorFEC
        End If
        
        If chkPlanillaConsolidada.Value = 1 Then
            Call REPORTE_PLANILLA_CONSOLIDADA
        End If
        
    Case "SALIR"
     Unload Me
   End Select

End Sub

Sub GENERA_DATAT()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_TRABAJADOR '" & Trim(Txtcod_Fabrica.Text) & "','T','" & dtpAnoMes.Year & "', '" & StrZero(dtpAnoMes.Month, 2) & "'")

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")
Open "c:\" + sruc + ".t01" For Output As #1



Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkDatosTrabajador.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
    'errores err.Number
  ErrorHandler err, "Generacion Interfases"
End Sub
Function getRUC(ByVal cod_fabrica As String)
Dim sruc As String
    sruc = Trim(DevuelveCampo("select num_ruc from tg_empresa where cod_fabrica = '" & cod_fabrica & "'", cCONNECT))
    getRUC = sruc
End Function

Sub GENERA_DATATOTROS()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_TRABAJADOR_Y_OTROS '" & Trim(Txtcod_Fabrica.Text) & "','T','" & dtpAnoMes.Year & "', '" & StrZero(dtpAnoMes.Month, 2) & "'")

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")
Open "c:\" + sruc + ".t00" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkDatosTrabajadorOtros.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
    'errores err.Number
    ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DiasNoTrab()
On Error GoTo Errox
Dim AUXRS As ADODB.Recordset

sfam1 = ""
sfam2 = ""

If Txtcod_Fabrica.Text = "001" Or Trim(Txtcod_Fabrica.Text) = "" Then
    Load frmSelecFamilias
    frmSelecFamilias.vempresa = "001"
    frmSelecFamilias.carga_lista
    frmSelecFamilias.Show vbModal
    sfam1 = frmSelecFamilias.sFam
    Unload frmSelecFamilias
End If

If Txtcod_Fabrica.Text = "002" Or Trim(Txtcod_Fabrica.Text) = "" Then
    Load frmSelecFamilias
    frmSelecFamilias.vempresa = "002"
    frmSelecFamilias.carga_lista
    frmSelecFamilias.Show vbModal
    sfam2 = frmSelecFamilias.sFam
    Unload frmSelecFamilias
End If

'Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_NO_TRABAJADOS_Y_NO_SUBSIDIADOS 'R', '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
'
Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_NO_TRABAJADOS_Y_NO_SUBSIDIADOS 'R', '" & Trim(Txtcod_Fabrica.Text) & "', '1', '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "', '" & dtpFecIni.Value & "', '" & dtpFecFin.Value & "','" & sfam1 & "','" & sfam2 & "'")
Dim oo As Object
Dim Ruta As String
Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")

If iresp = vbYes Then
    Ruta = vRuta & "\RH_DiasDiasNoTrab.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", AUXRS
Else
    Ruta = vRuta & "\RH_DiasDiasNoTrab.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "reporte", AUXRS.Source, cCONNECT
End If
Set oo = Nothing

Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub GENERA_DATA()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_SUBSIDIOS_OTROS_NO_LABORADOS '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','T'")

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")

Open "c:\0601" & RTrim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "" + sruc + ".snl" For Output As #1


Do While Not mRs.EOF
    Plin mRs!Data
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkDiasSubTrabajador.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")

'Unload Me

Exit Sub
errx:
    'errores err.Number
    ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATA1()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DERECHO_HABIENTES1 '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','T'")

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If


Close #1

Dim sruc As String
sruc = getRUC("001")


Open "c:\" + sruc + ".der" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkderechohabiente.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
    'errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATACOMPMODFORMATIVA()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_MODALIDAD_FORMATIVA '" & Trim(Txtcod_Fabrica.Text) & "','T','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If


Close #1

Dim sruc As String
sruc = getRUC("001")

Open "c:\" + sruc + ".t04" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkDatCompModFormativa.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
    'errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATACOMPPENS()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_PENSIONISTA '" & Trim(Txtcod_Fabrica.Text) & "','T','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If


Close #1
Dim sruc As String
sruc = getRUC("001")

Open "c:\" + sruc + ".t02" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkDatCompPens.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
    'errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub


Sub ReporteT()
On Error GoTo ErrorImpresion
Dim sEmpresa As String
Dim rs As New ADODB.Recordset
Dim oo As Object
    
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    
    iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
    If iresp = vbYes Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptDatosTrabajador.XLT"
        oo.Visible = True
        oo.Run "REPORTE", Me.Txtcod_Fabrica, cCONNECT, dtpAnoMes.Year, StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
        oo.Visible = True
    Else
        sRuta = vRuta & "\RptDatosTrabajador.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = sRuta
        oo.OfficeDocumentSheet = Replace(sRuta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "REPORTE"
        
        oo.Run Me.Txtcod_Fabrica, cCONNECT, dtpAnoMes.Year, StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
    End If
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub ReporteValidacionTrabajador()
On Error GoTo ErrorImpresion
Dim rs As New ADODB.Recordset
Dim oo As Object
    iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
    If iresp = vbYes Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptValidacionTrabajador.xlt"
        oo.Visible = True
        oo.Run "REPORTE", cCONNECT, dtpAnoMes.Year, StrZero(Format(dtpAnoMes.Value, "MM"), 2)
        oo.Visible = True
    Else
        sRuta = vRuta & "\RptValidacionTrabajador.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = sRuta
        oo.OfficeDocumentSheet = Replace(sRuta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "REPORTE"
        
        oo.Run cCONNECT, dtpAnoMes.Year, StrZero(Format(dtpAnoMes.Value, "MM"), 2)
    End If
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub ReporteOtros()
On Error GoTo ErrorImpresion
Dim sEmpresa As String
Dim rs As New ADODB.Recordset
Dim oo As Object
    
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
    If iresp = vbYes Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptDatosTrabajadorOtros.XLT"
        oo.Visible = True
        oo.Run "REPORTE", Trim(Txtcod_Fabrica.Text), cCONNECT, dtpAnoMes.Year, StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
            
        oo.Visible = True
    Else
        sRuta = vRuta & "\RptDatosTrabajadorOtros.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = sRuta
        oo.OfficeDocumentSheet = Replace(sRuta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "REPORTE"
        
        oo.Run Trim(Txtcod_Fabrica.Text), cCONNECT, dtpAnoMes.Year, StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
    End If
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub Reporte_DiasNoTrab()

On Error GoTo Errox
 
Dim AUXRS As ADODB.Recordset

    sfam1 = ""
    sfam2 = ""
    
    If Txtcod_Fabrica.Text = "001" Or Trim(Txtcod_Fabrica.Text) = "" Then
        Load frmSelecFamilias
        frmSelecFamilias.vempresa = "001"
        frmSelecFamilias.carga_lista
        frmSelecFamilias.Show vbModal
        sfam1 = frmSelecFamilias.sFam
        Unload frmSelecFamilias
    End If
        
    If Txtcod_Fabrica.Text = "002" Or Trim(Txtcod_Fabrica.Text) = "" Then
        Load frmSelecFamilias
        frmSelecFamilias.vempresa = "002"
        frmSelecFamilias.carga_lista
        frmSelecFamilias.Show vbModal
        sfam2 = frmSelecFamilias.sFam
        Unload frmSelecFamilias
    End If

'Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_NO_TRABAJADOS_Y_NO_SUBSIDIADOS 'R', '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
'
Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_NO_TRABAJADOS_Y_NO_SUBSIDIADOS 'R', '" & Trim(Txtcod_Fabrica.Text) & "', '1', '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "', '" & dtpFecIni.Value & "', '" & dtpFecFin.Value & "','" & sfam1 & "','" & sfam2 & "'")
  
Dim oo As Object
Dim Ruta As String
Ruta = ""

Ruta = vRuta & "\RH_DiasDiasNoTrab.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", AUXRS
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub Reporte()
On Error GoTo Errox
Dim AUXRS As ADODB.Recordset
Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_SUBSIDIOS_OTROS_NO_LABORADOS '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','R'")

'Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_SUBSIDIOS '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','R'")
'SET AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_NO_TRABAJADOS_Y_NO_SUBSIDIADOS 'T', '" & Trim(Txtcod_Fabrica.Text) & "', 1, '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "', '" & dtpFecIni.Value & "', '" & dtpFecFin.Value & "'")

Dim oo As Object
Dim Ruta As String
Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_DiasSubsidiados_NoLaborados.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", AUXRS
Else
    Ruta = vRuta & "\RH_DiasSubsidiados_NoLaborados.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run AUXRS.Source, cCONNECT
End If

Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub Reporte1()
On Error GoTo Errox
 
Dim AUXRS As ADODB.Recordset
Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DERECHO_HABIENTES1 '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','R'")
  
Dim oo As Object
Dim Ruta As String
Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_Datos_Derechohabientes1.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, TxtNom_Fabrica.Text, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2)
Else
    Ruta = vRuta & "\RH_Datos_Derechohabientes1.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, TxtNom_Fabrica.Text, Trim(Format(dtpAnoMes.Value, "YYYY")), _
           StrZero(Format(dtpAnoMes.Value, "MM"), 2)
End If
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub



Private Sub optOpciones_Click(Index As Integer)
    If optOpciones(Index).Value = True Then iOpcion = Index
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    dtpAnoMes.SetFocus
End If
End Sub
Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 2
    dtpAnoMes.SetFocus
End If
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Sub GENERA_DATACOMPROPRESSERV4()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Dim Nom_Archivo As String

Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DETALLE_COMPROBANTES_PRESTADORES_SERVICIOS_CUARTA_CATEGORIA '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','T'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")

Nom_Archivo = "0601" & Trim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & sruc
Open "c:\" + Nom_Archivo + ".4ta" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkComproPresServ4ta.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
'    errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATOSPRESSERV4()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Dim Nom_Archivo As String

Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_PRESTADOR_SERVICIOS '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','T'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")

Nom_Archivo = "0601" & Trim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & sruc
Open "c:\" + Nom_Archivo + ".ps4" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkPresServ4ta.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
'    errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub

Sub REPORTE_DATACOMPROPRESSERV4()
On Error GoTo Errox
Dim sEmpresa As String
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DETALLE_COMPROBANTES_PRESTADORES_SERVICIOS_CUARTA_CATEGORIA '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','R'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_COMPROBANTESPRESTADORES_SERVICIOS4TA.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
Else
    Ruta = vRuta & "\RH_COMPROBANTESPRESTADORES_SERVICIOS4TA.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
End If
Set oo = Nothing
Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub REPORTE_DATOSPRESSERV4()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim sEmpresa As String
Dim AUXRS As ADODB.Recordset

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_PRESTADOR_SERVICIOS '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','R'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_PRESTADORES_SERVICIOS4TA.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), RTrim(Right("00" & Format(dtpAnoMes.Value, "MM"), 2)), sEmpresa
Else
    Ruta = vRuta & "\RH_PRESTADORES_SERVICIOS4TA.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
           RTrim(Right("00" & Format(dtpAnoMes.Value, "MM"), 2)), sEmpresa
End If

Set oo = Nothing
Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub GENERA_DATOSREMUNTRABA()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DETALLE_REMUNERACION_TRABAJADOR 'T','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','" & txtCodTrabajadorIni.Text & "','" & txtCodTrabajadorFin.Text & "'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1
Dim sruc As String
sruc = getRUC("001")
Open "c:\0601" & RTrim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "" + sruc + ".rem" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkRemuneracionTrabajador.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")

'Unload Me

Exit Sub
errx:
'    errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATOSREMUNPENSI()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DETALLE_REMUNERACION_PENSIONISTA 'T','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")

Open "c:\0601" & RTrim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "" + sruc + ".pen" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkRemuneracionPensionista.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")

'Unload Me

Exit Sub
errx:
    'errores err.Number
    ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATOSREMUNMODFORM()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DETALLE_REMUNERACION_MODALIDAD_FORMATIVA 'T','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1
Dim sruc As String
sruc = getRUC("001")
Open "c:\0601" & RTrim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "" & sruc & ".for" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkRemuneracionModFormativa.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")

'Unload Me

Exit Sub
errx:
'    errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub


Sub GENERA_DATOSPERSPRESTSERV4TA()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_PERSONALES_PRESTADOR_SERVICIOS '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','T','" & Me.Txtcod_Fabrica & "'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")

Open "c:\" + sruc + ".t00" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkDatosPersPrestServ4ta.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
'    errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATOSJORNADALABORAL()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_JORNADA_LABORAL_TRABAJADOR 'T','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1
Dim sruc As String
sruc = getRUC("001")
Open "c:\0601" & RTrim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "" & sruc & ".jor" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkjornadalaboral.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")

'Unload Me

Exit Sub
errx:
'    errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub


Sub GENERA_DATOSESTABLELABORATRAB()
On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_ESTABLECIMIENTOS_DONDE_LABORA_TRABAJADOR 'T','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")

'Open "c:\0601" & RTrim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "" + sruc + ".tes" For Output As #1
Open "c:\RP_" + Trim(UCase(sruc)) + ".EST" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkEstLabTrabajador.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
'    errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub


Sub GENERA_DATOSESTABLE_MODFOR()
On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_ESTABLECIMIENTOS_MODALIDAD_FORMATIVA '" & Me.Txtcod_Fabrica & "', 'T', '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim sruc As String
sruc = getRUC("001")

Open "c:\0601" & RTrim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "" + sruc + ".mfe" For Output As #1


Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkDatosEstable_ModFor.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATOSPERIODO()

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_PERIODOS 'T','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1
Dim sruc As String
sruc = getRUC("001")

Open "c:\" + sruc + ".p00" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox(chkDatosPeriodo.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me

Exit Sub
errx:
'    errores err.Number
ErrorHandler err, "Generacion Interfases"
End Sub

Sub GENERA_DATOS_DIAS_NO_TRAB_PorFEC()
    On Error GoTo errx
    Dim mRs As ADODB.Recordset
    
    sfam1 = ""
    sfam2 = ""
    
    If Txtcod_Fabrica.Text = "001" Or Trim(Txtcod_Fabrica.Text) = "" Then
        Load frmSelecFamilias
        frmSelecFamilias.vempresa = "001"
        frmSelecFamilias.carga_lista
        frmSelecFamilias.Show vbModal
        sfam1 = frmSelecFamilias.sFam
        Unload frmSelecFamilias
    End If
        
    If Txtcod_Fabrica.Text = "002" Or Trim(Txtcod_Fabrica.Text) = "" Then
        Load frmSelecFamilias
        frmSelecFamilias.vempresa = "002"
        frmSelecFamilias.carga_lista
        frmSelecFamilias.Show vbModal
        sfam2 = frmSelecFamilias.sFam
        Unload frmSelecFamilias
    End If
'
    Set mRs = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_NO_TRABAJADOS_Y_NO_SUBSIDIADOS 'T', '" & Trim(Txtcod_Fabrica.Text) & "',2 , '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "', '" & dtpFecIni.Value & "', '" & dtpFecFin.Value & "','" & sfam1 & "','" & sfam2 & "'")
    
    If mRs.EOF Then
        Aviso "No se ha encontrado información", 2
        Exit Sub
    End If
    
    Close #1
    
    Dim sruc As String
    sruc = getRUC("001")
    
    Open "c:\0601" & RTrim(Format(dtpAnoMes.Value, "YYYY")) & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "V" + sruc + ".not" For Output As #1
    
    
    Do While Not mRs.EOF
        Plin mRs!Datos
        mRs.MoveNext
    Loop
    mRs.Close
    Set mRs = Nothing
    
    Close #1
    Call MsgBox(chkDiasNoTrab_PorFecha.Caption + vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
    
    'Unload Me
    
    Exit Sub
errx:
        'errores err.Number
        ErrorHandler err, "Generacion Interfases"
End Sub

Sub REPORTE_DATOSPERIODO()
On Error GoTo Errox
Dim sEmpresa As String
Dim AUXRS As ADODB.Recordset
Dim oo As Object
Dim Ruta As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_PERIODOS 'R','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
  
Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    
    Ruta = vRuta & "\RH_DATOSDEPERIODOS.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
    
Else
    Ruta = vRuta & "\RH_DATOSDEPERIODOS.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
           StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
End If

Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub


Sub REPORTE_DATOSESTABLELABORATRAB()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset
Dim sEmpresa As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_ESTABLECIMIENTOS_DONDE_LABORA_TRABAJADOR 'R','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_DATOSESTDONDELABORATRAB.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
Else
    Ruta = vRuta & "\RH_DATOSESTDONDELABORATRAB.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
           StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
End If
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub

'REPORTE_DATOSREMUNTRABA
Sub REPORTE_DATOSREMUNTRABA()
    On Error GoTo Errox
    Dim oo As Object
    Dim Ruta As String
    Dim AUXRS As ADODB.Recordset
    Dim sEmpresa As String
    
    
    strSQL = "EXEC RH_RTPS_INTERFASE_DETALLE_REMUNERACION_TRABAJADOR '" & "R" & _
                                                                  "','" & Me.Txtcod_Fabrica & _
                                                                  "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & _
                                                                  "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & _
                                                                  "','" & txtCodTrabajadorIni.Text & _
                                                                  "','" & txtCodTrabajadorFin.Text & "'"
    Set AUXRS = GetRecordset(cCONNECT, strSQL)
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    
    Ruta = ""
    iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
    If iresp = vbYes Then
        Ruta = vRuta & "\RH_DATOSDETAREMUNTRAB.XLT"
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
    Else
        Ruta = vRuta & "\RH_DATOSDETAREMUNTRAB.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "REPORTE"
        
        oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
            StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
    End If
    Set oo = Nothing
    
    Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

'REPORTE_DATOSREMUNTRABA
Sub REPORTE_DATOSREMUNTRABA1()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset
Dim sEmpresa As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DETALLE_REMUNERACION_TRABAJADOR 'R','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "','" & txtCodTrabajadorIni.Text & "','" & txtCodTrabajadorFin.Text & "',2")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel", vbInformation, "Aviso")

If AUXRS.RecordCount > 0 Then

        If iresp = 1 Then 'vbYes Then
            
            Ruta = vRuta & "\RH_DATOSDETAREMUNTRAB.XLT"
            Set oo = CreateObject("excel.application")
            oo.Workbooks.Open Ruta
            oo.Visible = True
            oo.DisplayAlerts = False
            
            oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
            
        Else
            Ruta = vRuta & "\RH_DATOSDETAREMUNTRAB.OTS"
            'Ruta = vRuta & "\RH_DATOSDETAREMUNTRAB.XLT"
            Set oo = CreateObject("ooBusiness.Calc")
            oo.OfficeTemplateSheet = Ruta
            oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
            oo.MacroLibraryName = "Library1"
            oo.MacroModuleName = "Module1"
            oo.MacroName = "REPORTE"
            
            oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
                StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
        End If
        
End If

Set oo = Nothing
Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub REPORTE_DATOSREMUNPENSI()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset
Dim sEmpresa As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DETALLE_REMUNERACION_PENSIONISTA 'R','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_DATOSDETAREMUNPENS.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
Else
    Ruta = vRuta & "\RH_DATOSDETAREMUNTRAB.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
        StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
End If

Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub


Sub REPORTE_DATOSREMUNMODFORM()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset
Dim sEmpresa As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DETALLE_REMUNERACION_MODALIDAD_FORMATIVA 'R','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_DATOSDETAREMUNMODFORM.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
Else
    Ruta = vRuta & "\RH_DATOSDETAREMUNMODFORM.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
        StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
End If
Set oo = Nothing

Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub REPORTE_JORNADATRABAJO()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset
Dim sEmpresa As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_JORNADA_LABORAL_TRABAJADOR 'R','" & Me.Txtcod_Fabrica & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_DATOSJORNADALABORAL.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
Else
    Ruta = vRuta & "\RH_DATOSJORNADALABORAL.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
        StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
End If

Set oo = Nothing
Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub REPORTE_COMPMODFORMATIVA()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset
Dim sEmpresa As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_MODALIDAD_FORMATIVA '" & Trim(Txtcod_Fabrica.Text) & "','R','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

If AUXRS.RecordCount > 0 Then

        Ruta = ""
        iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
        If iresp = vbYes Then
            Ruta = vRuta & "\RH_Complementarios_ModFormativa.XLT"
            Set oo = CreateObject("excel.application")
            oo.Workbooks.Open Ruta
            oo.Visible = True
            oo.DisplayAlerts = False
            oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
        Else
            Ruta = vRuta & "\RH_Complementarios_ModFormativa.OTS"
            Set oo = CreateObject("ooBusiness.Calc")
            oo.OfficeTemplateSheet = Ruta
            oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
            oo.MacroLibraryName = "Library1"
            oo.MacroModuleName = "Module1"
            oo.MacroName = "REPORTE"
            
            oo.Run AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
                   StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa, cCONNECT
        End If

End If
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub REPORTE_COMPPENSIONISTAS()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset
Dim sEmpresa As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_PENSIONISTA '" & Me.Txtcod_Fabrica & "','R','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
  
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_Complementarios_Pensionistas.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
Else
    Ruta = vRuta & "\RH_Complementarios_Pensionistas.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
        StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
End If
Set oo = Nothing

Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub REPORTE_DATOSPRESTSERV4TA()
On Error GoTo Errox
Dim oo As Object
Dim Ruta As String
Dim AUXRS As ADODB.Recordset
Dim sEmpresa As String

Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_PENSIONISTA '" & Me.Txtcod_Fabrica & "','R','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
If iresp = vbYes Then
    Ruta = vRuta & "\RH_DATOSPERSPRESTSERV4TA.XLT"
    'Ruta = vRuta & "\RH_Complementarios_Pensionistas.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Me.TxtNom_Fabrica, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), cCONNECT, sEmpresa
Else
    Ruta = vRuta & "\RH_DATOSPERSPRESTSERV4TA.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", Me.TxtNom_Fabrica, Trim(Format(dtpAnoMes.Value, "YYYY")), _
        StrZero(Format(dtpAnoMes.Value, "MM"), 2), cCONNECT, sEmpresa
End If
'oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), RTrim(Right("00" & Format(dtpAnoMes.Value, "MM"), 2))
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub REPORTE_EST_MOD_FOR()
On Error GoTo Errox
Dim sEmpresa As String
 
Dim AUXRS As ADODB.Recordset
Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DATOS_ESTABLECIMIENTOS_MODALIDAD_FORMATIVA '" & Me.Txtcod_Fabrica & "','', '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Dim oo As Object
Dim Ruta As String
Ruta = ""
iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")

If iresp = vbYes Then
    Ruta = vRuta & "\RH_DATOS_ESTPRES_MODFOR.XLT"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", AUXRS, Trim(Format(dtpAnoMes.Value, "YYYY")), StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
Else
    Ruta = vRuta & "\RH_DATOSDETAREMUNTRAB.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "REPORTE"
    
    oo.Run "Reporte", AUXRS.Source, Trim(Format(dtpAnoMes.Value, "YYYY")), _
        StrZero(Format(dtpAnoMes.Value, "MM"), 2), sEmpresa
End If

Set oo = Nothing

Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

Sub REPORTE_DIAS_NO_TRAB_PorFEC()
On Error GoTo Errox
Dim AUXRS As ADODB.Recordset
    
    sfam1 = ""
    sfam2 = ""
    
    If Txtcod_Fabrica.Text = "001" Or Trim(Txtcod_Fabrica.Text) = "" Then
        Load frmSelecFamilias
        frmSelecFamilias.vempresa = "001"
        frmSelecFamilias.carga_lista
        frmSelecFamilias.Show vbModal
        sfam1 = frmSelecFamilias.sFam
        Unload frmSelecFamilias
    End If
    
    If Txtcod_Fabrica.Text = "002" Or Trim(Txtcod_Fabrica.Text) = "" Then
        Load frmSelecFamilias
        frmSelecFamilias.vempresa = "002"
        frmSelecFamilias.carga_lista
        frmSelecFamilias.Show vbModal
        sfam2 = frmSelecFamilias.sFam
        Unload frmSelecFamilias
    End If

    'Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_NO_TRABAJADOS_Y_NO_SUBSIDIADOS 'R', '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "'")
   '
    Set AUXRS = GetRecordset(cCONNECT, "RH_RTPS_INTERFASE_DIAS_NO_TRABAJADOS_Y_NO_SUBSIDIADOS 'R', '" & Trim(Txtcod_Fabrica.Text) & "', '2', '" & Trim(Format(dtpAnoMes.Value, "YYYY")) & "','" & StrZero(Format(dtpAnoMes.Value, "MM"), 2) & "', '" & dtpFecIni.Value & "', '" & dtpFecFin.Value & "','" & sfam1 & "','" & sfam2 & "'")
      
    Dim oo As Object
    Dim Ruta As String
    Ruta = ""
    iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
    If iresp = vbYes Then
        Ruta = vRuta & "\RH_DiasDiasNoTrab.XLT"
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "reporte", AUXRS
    Else
        Ruta = vRuta & "\RH_DiasDiasNoTrab.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "REPORTE"
        
        oo.Run "reporte", AUXRS.Source, cCONNECT
    End If
Set oo = Nothing
Exit Sub
Errox:
    ErrorHandler err, "Reporte"
End Sub

'--+------------------------------------------------------------------------------------------------------------+--
'==> PLANILLA CONSOLIDADA
'--+------------------------------------------------------------------------------------------------------------+--
Private Sub REPORTE_PLANILLA_CONSOLIDADA()
Dim oo As Object
Dim oRs As New Recordset
Dim sRutaLogo As String
Dim sFabrica As String
Dim sTipoPlanilla As String
Dim sTitulo As String
Dim sOpcionVER As String, Ruta As String
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo,'') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    sOpcionVER = IIf(optOpcionReporte(0).Value = True, "D", "R")
    strSQL = "EXEC rh_sm_muestra_planilla_Detallada_CONSOLIDADA '" & Trim(Txtcod_Fabrica) & "', '" & Trim(Txt_Tipo) & "', '" & Format(dtpAnoMes.Value, "YYYY") & "', '" & Right("00" & Format(dtpAnoMes.Value, "MM"), 2) & "', '" & CStr(iOpcion) & "', '" & sOpcionVER & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    sFabrica = IIf(Len(Trim(TxtNom_Fabrica)) > 0, "[ " & Trim(TxtNom_Fabrica) & " ]", Empty)
    sTipoPlanilla = IIf(Len(Trim(Txt_Planilla)) > 0, "[ " & Trim(Txt_Planilla) & " ]", Empty)
    sTitulo = Trim(sFabrica & " - " & sTipoPlanilla)
    If sTitulo = " - " Then sTitulo = Empty
    If Mid(sTitulo, 3, 1) = "[" Then sTitulo = sTipoPlanilla
    If Right(sTitulo, 1) = "-" Then sTitulo = sFabrica
    iresp = MsgBox("Desea imprimir en excel? ", vbYesNo + vbQuestion, "Aviso")
    If iresp = vbYes Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\rptPlanillaConsolidada.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        
        oo.Run "reporte", sRutaLogo, oRs, sFabrica, sTipoPlanilla, sTitulo
    Else
        Ruta = vRuta & "\rptPlanillaConsolidada.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "REPORTE"
        
        oo.Run "reporte", sRutaLogo, oRs.Source, sFabrica, sTipoPlanilla, sTitulo
    End If
    
Set oo = Nothing
Exit Sub
Errox:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        If Txt_Tipo <> "" Then dtpAnoMes.SetFocus
    End If
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If
End Sub


Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    FunctButt1.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

'--+------------------------------------------------------------------------------------------------------------+--
