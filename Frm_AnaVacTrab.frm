VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_AnaVacTrab 
   Caption         =   "MAESTRO PERSONAL"
   ClientHeight    =   7020
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14280
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   14280
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraModificarDia 
      Height          =   2535
      Left            =   5280
      TabIndex        =   26
      Top             =   3840
      Visible         =   0   'False
      Width           =   5895
      Begin VB.CheckBox optFecha 
         Caption         =   "Rango de Fecha"
         Height          =   255
         Left            =   120
         TabIndex        =   32
         Top             =   2040
         Width           =   1695
      End
      Begin VB.TextBox txtobservacion 
         Height          =   285
         Left            =   1440
         TabIndex        =   28
         Top             =   720
         Width           =   4335
      End
      Begin VB.TextBox TxtDia 
         Height          =   285
         Left            =   1440
         MaxLength       =   4
         TabIndex        =   27
         Top             =   360
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   375
         Left            =   1920
         TabIndex        =   29
         Top             =   2040
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   661
         Custom          =   $"Frm_AnaVacTrab.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   350
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1680
         TabIndex        =   33
         Top             =   1080
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   60030977
         CurrentDate     =   39092
      End
      Begin MSComCtl2.DTPicker dtpfin 
         Height          =   315
         Left            =   1680
         TabIndex        =   36
         Top             =   1440
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   60030977
         CurrentDate     =   39092
      End
      Begin VB.Label lblFin 
         Caption         =   "Fecha Fin"
         Height          =   255
         Left            =   360
         TabIndex        =   35
         Top             =   1500
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label lblInicio 
         Caption         =   "Fecha Inicio"
         Height          =   255
         Left            =   240
         TabIndex        =   34
         Top             =   1140
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label Label6 
         Caption         =   "Observación : "
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label7 
         Caption         =   "Nro de dias:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1335
      Left            =   3248
      TabIndex        =   18
      Top             =   4080
      Width           =   3375
      Begin VB.TextBox txtmes 
         Height          =   285
         Left            =   2280
         MaxLength       =   2
         TabIndex        =   22
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox txtano 
         Height          =   285
         Left            =   720
         MaxLength       =   4
         TabIndex        =   21
         Top             =   360
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   375
         Left            =   480
         TabIndex        =   23
         Top             =   840
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   661
         Custom          =   $"Frm_AnaVacTrab.frx":0096
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   350
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         Caption         =   "Mes:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1800
         TabIndex        =   20
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "Año:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   19
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "INCORPORAR"
      Height          =   1935
      Left            =   1995
      TabIndex        =   12
      Top             =   2040
      Width           =   5895
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   1680
         TabIndex        =   17
         Top             =   1200
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_AnaVacTrab.frx":012C
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   1320
         MaxLength       =   1
         TabIndex        =   16
         Top             =   495
         Width           =   420
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   2595
         TabIndex        =   14
         Top             =   495
         Width           =   3105
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   1755
         MaxLength       =   4
         TabIndex        =   13
         Top             =   495
         Width           =   780
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   15
         Top             =   540
         Width           =   1065
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   0
      TabIndex        =   6
      Top             =   6240
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   1191
      Custom          =   $"Frm_AnaVacTrab.frx":01C2
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   650
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4335
      Left            =   120
      TabIndex        =   11
      Top             =   1680
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   7646
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_AnaVacTrab.frx":051F
      Column(2)       =   "Frm_AnaVacTrab.frx":05E7
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_AnaVacTrab.frx":068B
      FormatStyle(2)  =   "Frm_AnaVacTrab.frx":07C3
      FormatStyle(3)  =   "Frm_AnaVacTrab.frx":0873
      FormatStyle(4)  =   "Frm_AnaVacTrab.frx":0927
      FormatStyle(5)  =   "Frm_AnaVacTrab.frx":09FF
      FormatStyle(6)  =   "Frm_AnaVacTrab.frx":0AB7
      ImageCount      =   0
      PrinterProperties=   "Frm_AnaVacTrab.frx":0B97
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9735
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Left            =   6120
         TabIndex        =   37
         Top             =   1080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   60030977
         CurrentDate     =   39092
      End
      Begin VB.TextBox txtapellido 
         Height          =   285
         Left            =   1920
         TabIndex        =   24
         Top             =   1080
         Width           =   3105
      End
      Begin VB.CommandButton cmd_Buscar 
         Caption         =   "Buscar"
         Height          =   615
         Left            =   8280
         TabIndex        =   7
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   5520
         TabIndex        =   3
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   6000
         TabIndex        =   4
         Top             =   240
         Width           =   1575
      End
      Begin VB.ComboBox cmb_Estableci 
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   675
         Width           =   2175
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1780
         TabIndex        =   2
         Top             =   240
         Width           =   2145
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   1
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label8 
         Caption         =   "Fecha:"
         Height          =   255
         Left            =   5520
         TabIndex        =   38
         Top             =   1140
         Width           =   615
      End
      Begin VB.Label Label5 
         Caption         =   "Apellido del Trabajador :"
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   1080
         Width           =   2055
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Categoria:"
         Height          =   195
         Left            =   4680
         TabIndex        =   10
         Top             =   240
         Width           =   720
      End
      Begin VB.Label Label1 
         Caption         =   "Planta:"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Empresa:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Width           =   660
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10800
      Top             =   3960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_AnaVacTrab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public oParent As Object
Dim strSQL As String
Dim vTipo As String
Dim vCod As String
Dim vcod_trabajador As String

Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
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
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If

        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub CARGA_COMBOS()
    Dim strSQL As String
    strSQL = "SELECT cod_establecimiento + ' - ' + des_establecimiento FROM rh_establecimientos WHERE cod_fabrica = '" & Trim(Me.Txtcod_Fabrica.Text) & "'"
    Call LlenaCombo(Me.cmb_Estableci, strSQL, cCONNECT)
End Sub


Private Sub cmb_Estableci_GotFocus()
Call CARGA_COMBOS
End Sub

Private Sub cmb_Estableci_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Me.cmd_Buscar.SetFocus
End If
End Sub

Sub Cargar_Grid()
On Error GoTo Fall
Dim strSQL As String
    strSQL = "RH_MUESTRA_OPERARIOS_ANALISIS_VACACIONES '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_Tipo.Text) & "','" & Left(Me.cmb_Estableci.Text, 2) & "','" & Trim(txtapellido.Text) & "','N','" & Me.DTPicker1.Value & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.Columns("Tip_Trabajador").Caption = "Tipo"
    GridEX1.Columns("Tip_Trabajador").Width = 300
    GridEX1.Columns("Cod_trabajador").Caption = "Codigo"
    GridEX1.Columns("Cod_trabajador").Width = 800
    GridEX1.Columns("Centro_Costo").Visible = False
    GridEX1.Columns("Programado").Caption = "Programado para ser uso de vacaciones"
    GridEX1.Columns("Programado").Width = 3000
    GridEX1.Columns("Ultimo_Periodo_Pago").Visible = False
Exit Sub
Fall:
    MsgBox Err.Description
End Sub

Private Sub cmd_Buscar_Click()
Cargar_Grid
Me.FunctButt1.SetFocus
End Sub

Private Sub Form_Load()
Me.Frame2.Visible = False
Me.Frame3.Visible = False
Me.DTPicker1.Value = Date
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim ano As String
Dim mes As String
Select Case ActionName
    Case "VERHIST"
        If GridEX1.RowCount = 0 Then Exit Sub
        Frm_Detalle_Vacaciones.Stip_Trabajador = Me.Txt_Tipo.Text
        Frm_Detalle_Vacaciones.Scod_Trabajador = GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)
        Frm_Detalle_Vacaciones.Scod_Fabrica = Me.Txtcod_Fabrica.Text
        Frm_Detalle_Vacaciones.Caption = Frm_Detalle_Vacaciones.Caption & " : " & GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)
        Frm_Detalle_Vacaciones.Show 1
    Case "INCORPORAR"
        Me.Frame2.Visible = True
        Me.TxtTip_Trabajador.Text = Txt_Tipo.Text
        Me.TxtTip_Trabajador.SetFocus
    Case "BAJA"
        If MsgBox("Desea Dar de Baja", vbInformation + vbYesNo, "Mensaje del Sistema") = vbYes Then
         Baja
        End If
    Case "REPROGRAMA"
        vTipo = "R"
         Me.Frame3.Visible = True
         ano = Left(GridEX1.Value(GridEX1.Columns("Programado").Index), 4)
         mes = Mid(GridEX1.Value(GridEX1.Columns("Programado").Index), 6, 2)
         Me.txtano.Text = ano
         Me.txtmes.Text = mes
         Me.txtano.SetFocus
    Case "IMPMES"
        vTipo = "I"
        Me.Frame3.Visible = True
        Me.txtano.Text = Year(Date)
        Me.txtano.SetFocus
    Case "IMPRECO"
        vTipo = "J"
'        Me.Frame3.Visible = True
        Imp_Reporte
'        Me.txtano.SetFocus
     Case "MODIFICARDIA"
     If GridEX1.RowCount = 0 Then Exit Sub
     
         Me.fraModificarDia.Visible = True
         TxtDia.Text = GridEX1.Value(GridEX1.Columns("Dias").Index)
         txtobservacion.Text = GridEX1.Value(GridEX1.Columns("Observacion").Index)
         TxtDia.SetFocus
         lblInicio.Visible = False
         lblFin.Visible = False
         dtpfin.Visible = False
         dtpInicio.Visible = False
         optFecha.Value = Unchecked
    
    Case "IMPANUAL"
    Call Imp_Reporte_Anual
   
   Case "IMPTRABAJADORESBAJA"
   Call Imp_Reporte_Trabajadores_Baja
   
    Case "SALIR"
        Unload Me
End Select
End Sub

Sub Imp_Reporte()
Dim strSQL As String
Dim Adors As New ADODB.Recordset
Dim sEmpresa As String
Dim vEx As String
Dim ano As String, mes As String
Dim uu As Object
On Error GoTo Fall
    strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sEmpresa = DevuelveCampo(strSQL, cCONNECT)
    If vTipo = "I" Then
        vEx = "x"
        strSQL = "EXEC rh_muestra_periodo_vacacional_mensual_programado '" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Trim(Me.txtano.Text) & "','" & Trim(Me.txtmes.Text) & "','" & Trim(Me.Txt_Tipo.Text) & "','" & Mid(Me.cmb_Estableci.Text, 1, 2) & "','S',''"
        ano = Me.txtano.Text
        mes = Me.txtmes.Text
    Else
        vEx = "y"
        strSQL = "EXEC rh_muestra_periodo_vacacional_mensual_programado '" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Left(GridEX1.Value(GridEX1.Columns("Programado").Index), 4) & "','" & Mid(GridEX1.Value(GridEX1.Columns("Programado").Index), 6, 2) & "','" & Trim(Me.Txt_Tipo.Text) & "','" & Mid(Me.cmb_Estableci.Text, 1, 2) & "','S','" & GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index) & "'"
        ano = Left(GridEX1.Value(GridEX1.Columns("Programado").Index), 4)
        mes = Mid(GridEX1.Value(GridEX1.Columns("Programado").Index), 6, 2)
    End If

    Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set uu = CreateObject("Excel.Application")
    uu.Workbooks.Open vRuta & "\Rpt_ImpMes.XLT"
    uu.Visible = True
    uu.DisplayAlerts = False
    uu.Run "REPORTE", Adors, sEmpresa, Trim(Me.TxtNom_Fabrica.Text), Me.Txt_Planilla.Text, "AÑO: " & ano & " MES: " & mes, vEx, Mid(Me.cmb_Estableci.Text, 2, 51)
    
Exit Sub
Fall:
    MsgBox Err.Description
End Sub




Sub Imp_Reporte_Vacacional()
Dim strSQL As String
Dim Adors As New ADODB.Recordset
Dim sEmpresa As String
Dim vEx As String
Dim ano As String, mes As String
Dim uu As Object
On Error GoTo Fall
    strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sEmpresa = DevuelveCampo(strSQL, cCONNECT)
    If vTipo = "I" Then
        vEx = "x"
        strSQL = "EXEC rh_muestra_periodo_vacacional_mensual_programado '" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Trim(Me.txtano.Text) & "','" & Trim(Me.txtmes.Text) & "','" & Trim(Me.Txt_Tipo.Text) & "','" & Mid(Me.cmb_Estableci.Text, 1, 2) & "','S',''"
        ano = Me.txtano.Text
        mes = Me.txtmes.Text
    Else
        vEx = "y"
        strSQL = "EXEC rh_muestra_periodo_vacacional_mensual_programado '" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Left(GridEX1.Value(GridEX1.Columns("Programado").Index), 4) & "','" & Mid(GridEX1.Value(GridEX1.Columns("Programado").Index), 6, 2) & "','" & Trim(Me.Txt_Tipo.Text) & "','" & Mid(Me.cmb_Estableci.Text, 1, 2) & "','S','" & GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index) & "'"
        ano = Left(GridEX1.Value(GridEX1.Columns("Programado").Index), 4)
        mes = Mid(GridEX1.Value(GridEX1.Columns("Programado").Index), 6, 2)
    End If

    Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set uu = CreateObject("Excel.Application")
    uu.Workbooks.Open vRuta & "\Rpt_ImpMes_Vacacional.XLT"
    uu.Visible = True
    uu.DisplayAlerts = False
    uu.Run "REPORTE", Adors, sEmpresa, Trim(Me.TxtNom_Fabrica.Text), Me.Txt_Planilla.Text, "AÑO: " & ano & " MES: " & mes, vEx, Mid(Me.cmb_Estableci.Text, 2, 51)
    
Exit Sub
Fall:
    MsgBox Err.Description
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
         Alta
         Me.Frame2.Visible = False
    Case "CANCELAR"
        TxtTip_Trabajador.Text = ""
        TxtCod_Trabajador.Text = ""
        TxtNom_Trabajador.Text = ""
        Me.Frame2.Visible = False
End Select
End Sub


Sub Imp_Reporte_Anual()
Dim strSQL As String
Dim Adors As New ADODB.Recordset
Dim sEmpresa As String
Dim uu As Object
On Error GoTo Fall
    strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sEmpresa = DevuelveCampo(strSQL, cCONNECT)
    strSQL = "RH_MUESTRA_OPERARIOS_ANALISIS_VACACIONES '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_Tipo.Text) & "','" & Left(Me.cmb_Estableci.Text, 2) & "','" & Trim(txtapellido.Text) & "','S','" & Me.DTPicker1.Value & "'"
    Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set uu = CreateObject("Excel.Application")
    uu.Workbooks.Open vRuta & "\Rpt_Imp_Ano_Vacacional.XLT"
    uu.Visible = True
    uu.DisplayAlerts = False
    uu.Run "Reporte", sEmpresa, Adors, Trim(Me.TxtNom_Fabrica.Text), ""
Exit Sub
Fall:
    MsgBox Err.Description
End Sub


Sub Imp_Reporte_Trabajadores_Baja()
Dim strSQL As String
Dim Adors As New ADODB.Recordset
Dim sEmpresa As String
Dim rutaLogo As String
Dim uu As Object
On Error GoTo Fall
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    strSQL = "exec RH_MUESTRA_OPERARIOS_BAJA_ANALISIS_VACACIONES "
    Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set uu = CreateObject("Excel.Application")
    uu.Workbooks.Open vRuta & "\Rpt_Lista_Trabajadores_Baja.XLT"
    uu.Visible = True
    uu.DisplayAlerts = False
    uu.Run "Reporte", Adors, rutaLogo
Exit Sub
Fall:
    MsgBox Err.Description
End Sub

Sub Alta()
On Error GoTo Fall
strSQL = "RH_MUESTRA_OPERARIOS_ANALISIS_VACACIONES_ALTA_BAJA 'A','" & Me.Txtcod_Fabrica.Text & "','" & Trim(Me.TxtTip_Trabajador.Text) & "','" & Trim(TxtCod_Trabajador.Text) & "'"
ExecuteSQL cCONNECT, strSQL
MsgBox "PROCESO INCORPORAR CONCLUYO SATISFACTORIAMENTE", vbOKOnly
Cargar_Grid
Exit Sub
Fall:
MsgBox Err.Description
End Sub

Sub Baja()
On Error GoTo Fall
strSQL = "RH_MUESTRA_OPERARIOS_ANALISIS_VACACIONES_ALTA_BAJA 'B','" & Me.Txtcod_Fabrica.Text & "','" & Trim(Me.Txt_Tipo.Text) & "','" & GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index) & "'"
ExecuteSQL cCONNECT, strSQL
MsgBox "PROCESO DAR DE BAJA, CONCLUYO SATISFACTORIAMENTE", vbOKOnly
 Cargar_Grid
 Exit Sub
Fall:
MsgBox Err.Description
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        If vTipo = "R" Then
            Reprograma
            Me.txtano.Text = ""
            Me.txtmes.Text = ""
            Me.Frame3.Visible = False
            Call GridEX1.Find(GridEX1.Columns("Cod_trabajador").Index, jgexEqual, vCod)
        Else
            Imp_Reporte_Vacacional
            
            Me.txtano.Text = ""
            Me.txtmes.Text = ""
            Me.Frame3.Visible = False
        End If
    Case "CANCELAR"
        Me.txtmes.Text = ""
        Me.txtano.Text = ""
        Me.Frame3.Visible = False
End Select
End Sub

Sub Reprograma()
On Error GoTo Fall
vCod = GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)
strSQL = "RH_ACTUALIZA_OPERARIOS_ANALISIS_VACACIONES_ANOMES '" & Me.Txtcod_Fabrica.Text & "','" & Trim(Me.Txt_Tipo.Text) & "','" & vCod & "','" & Me.txtano.Text & "','" & Me.txtmes.Text & "'"
ExecuteSQL cCONNECT, strSQL
MsgBox "PROCESO REPROGRAMO SATISFACTORIAMENTE", vbOKOnly
Cargar_Grid
Exit Sub
Fall:
MsgBox Err.Description
End Sub

Sub ModificarDia()
On Error GoTo Fall
Dim vtip_trabajador As String
Dim vperiodo As String
Dim vformato_periodo As String

vcod_trabajador = GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)
vtip_trabajador = GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)
vperiodo = GridEX1.Value(GridEX1.Columns("Programado").Index)
vformato_periodo = Mid(vperiodo, 1, 4) & Mid(vperiodo, InStr(vperiodo, "-") + 1)
If optFecha.Value = Checked Then
strSQL = "EXEC RH_ACTUALIZA_OPERARIOS_ANALISIS_VACACIONES_PERIODO_DIAS '" & Me.Txtcod_Fabrica.Text & "','" & vtip_trabajador & "','" & vcod_trabajador & "','" & Trim(vformato_periodo) & "','" & Me.TxtDia.Text & "','" & txtobservacion.Text & "','" & dtpInicio.Value & "','" & dtpfin.Value & "'"
Else
strSQL = "EXEC RH_ACTUALIZA_OPERARIOS_ANALISIS_VACACIONES_PERIODO_DIAS '" & Me.Txtcod_Fabrica.Text & "','" & vtip_trabajador & "','" & vcod_trabajador & "','" & Trim(vformato_periodo) & "','" & Me.TxtDia.Text & "','" & txtobservacion.Text & "',null,null"

End If

ExecuteSQL cCONNECT, strSQL
MsgBox "PROCESO REALIZADO SATISFACTORIAMENTE", vbOKOnly
fraModificarDia.Visible = False

Cargar_Grid
Exit Sub
Fall:
MsgBox Err.Description
End Sub


Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
     If GridEX1.RowCount = 0 Then Exit Sub
     
      ModificarDia
      Me.TxtDia.Text = ""
      Me.txtobservacion.Text = ""
      Me.fraModificarDia.Visible = False
      Call GridEX1.Find(GridEX1.Columns("Cod_trabajador").Index, jgexEqual, vcod_trabajador)
      
    Case "CANCELAR"
      Me.TxtDia.Text = ""
      Me.txtobservacion.Text = ""
      Me.fraModificarDia.Visible = False
     
End Select
End Sub

Private Sub optFecha_Click()

If optFecha.Value = Checked Then
TxtDia.SetFocus
dtpInicio.Value = Date
dtpfin.Value = Date
lblInicio.Visible = True
lblFin.Visible = True
dtpInicio.Visible = True
dtpfin.Visible = True

Else
TxtDia.SetFocus
lblInicio.Visible = False
lblFin.Visible = False
dtpInicio.Visible = False
dtpfin.Visible = False
End If



End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        cmb_Estableci.SetFocus
    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        Me.cmb_Estableci.SetFocus
   End If
End Sub

Private Sub txtano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.txtmes.SetFocus
End If
Call SoloNumeros(Me.txtano, KeyAscii, False, 0, 4)
End Sub

Private Sub txtapellido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmd_Buscar.SetFocus
    End If
End Sub


Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        Me.Txt_Tipo.SetFocus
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
    End Select
    Codigo = ""
    Descripcion = ""
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    FunctButt2.SetFocus
End If
End Sub

Private Sub TxtDia_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.txtobservacion.SetFocus
    Else
   Call SoloNumeros(TxtDia, KeyAscii, False, 0, 2)
   
End If
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.FunctButt3.SetFocus
End If
Call SoloNumeros(Me.txtmes, KeyAscii, False, 0, 2)
End Sub

Private Sub txtmes_LostFocus()
 txtmes = LPad(txtmes, 2, "0")
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        FunctButt2.SetFocus
    End If
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Private Sub txtobservacion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt4.SetFocus
End If
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtCod_Trabajador.SetFocus
End If
End Sub
