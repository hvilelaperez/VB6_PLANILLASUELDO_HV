VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmComposturaXRango 
   Caption         =   "Auditoria Lavanderia"
   ClientHeight    =   7065
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11580
   LinkTopic       =   "Form1"
   ScaleHeight     =   7065
   ScaleWidth      =   11580
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraReporte 
      Caption         =   "Reporte por Rango"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   2040
      TabIndex        =   18
      Top             =   4200
      Visible         =   0   'False
      Width           =   6135
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   1800
         TabIndex        =   24
         Top             =   1200
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmComposturaXRango.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox TxtTipo_Producto 
         Height          =   285
         Left            =   1320
         TabIndex        =   22
         Top             =   720
         Width           =   615
      End
      Begin VB.TextBox TxtDescripcion 
         Height          =   285
         Left            =   1920
         TabIndex        =   23
         Top             =   720
         Width           =   4095
      End
      Begin MSComCtl2.DTPicker DTPDesde 
         Height          =   255
         Left            =   1200
         TabIndex        =   20
         Top             =   280
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   450
         _Version        =   393216
         Format          =   62980097
         CurrentDate     =   38589
      End
      Begin MSComCtl2.DTPicker DTPHasta 
         Height          =   255
         Left            =   4080
         TabIndex        =   21
         Top             =   285
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   450
         _Version        =   393216
         Format          =   62980097
         CurrentDate     =   38589
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Producto"
         Height          =   195
         Left            =   120
         TabIndex        =   26
         Top             =   840
         Width           =   1005
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Hasta"
         Height          =   195
         Left            =   3480
         TabIndex        =   25
         Top             =   360
         Width           =   420
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Desde"
         Height          =   195
         Left            =   480
         TabIndex        =   19
         Top             =   360
         Width           =   465
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11535
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   555
         Left            =   9960
         TabIndex        =   16
         Top             =   495
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   979
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1200
         ControlHeigth   =   550
         ControlSeparator=   110
      End
      Begin VB.Frame FraNP 
         Height          =   975
         Left            =   1800
         TabIndex        =   6
         Top             =   530
         Visible         =   0   'False
         Width           =   7695
         Begin VB.TextBox TxtNom_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2040
            TabIndex        =   9
            Text            =   "HIALPESA"
            Top             =   240
            Width           =   4215
         End
         Begin VB.TextBox TxtCod_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1440
            TabIndex        =   8
            Text            =   "001"
            Top             =   240
            Width           =   615
         End
         Begin VB.TextBox TxtCod_OrdPro 
            Height          =   285
            Left            =   1440
            MaxLength       =   5
            TabIndex        =   7
            Top             =   600
            Width           =   735
         End
         Begin VB.Label LblDes_EstPro 
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   2280
            TabIndex        =   12
            Top             =   600
            Width           =   3975
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica : "
            Height          =   195
            Left            =   120
            TabIndex        =   11
            Top             =   330
            Width           =   660
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "NP : "
            Height          =   195
            Left            =   120
            TabIndex        =   10
            Top             =   690
            Width           =   360
         End
      End
      Begin VB.OptionButton OptTela 
         Caption         =   "Tela"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton OptNP 
         Caption         =   "NP"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   1155
         Width           =   1455
      End
      Begin VB.OptionButton OptFecha 
         Caption         =   "Fecha Auditoria"
         Height          =   195
         Left            =   120
         TabIndex        =   2
         Top             =   270
         Value           =   -1  'True
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   285
         Left            =   1920
         TabIndex        =   3
         Top             =   255
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         Format          =   62980097
         CurrentDate     =   38384
      End
      Begin VB.Frame FraTela 
         Height          =   735
         Left            =   1800
         TabIndex        =   13
         Top             =   600
         Visible         =   0   'False
         Width           =   7695
         Begin VB.TextBox Txtcod_Tela 
            Height          =   285
            Left            =   240
            TabIndex        =   15
            Top             =   240
            Width           =   1170
         End
         Begin VB.TextBox TxtDes_Tela 
            Height          =   285
            Left            =   1440
            TabIndex        =   14
            Top             =   240
            Width           =   6015
         End
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4815
      Left            =   0
      TabIndex        =   0
      Top             =   1560
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   8493
      Version         =   "2.0"
      PreviewRowIndent=   0
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmComposturaXRango.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmComposturaXRango.frx":03AA
      Column(2)       =   "FrmComposturaXRango.frx":0472
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmComposturaXRango.frx":0516
      FormatStyle(2)  =   "FrmComposturaXRango.frx":064E
      FormatStyle(3)  =   "FrmComposturaXRango.frx":06FE
      FormatStyle(4)  =   "FrmComposturaXRango.frx":07B2
      FormatStyle(5)  =   "FrmComposturaXRango.frx":088A
      FormatStyle(6)  =   "FrmComposturaXRango.frx":0942
      ImageCount      =   1
      ImagePicture(1) =   "FrmComposturaXRango.frx":0A22
      PrinterProperties=   "FrmComposturaXRango.frx":0D3C
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   525
      Left            =   1560
      TabIndex        =   17
      Top             =   6480
      Width           =   7650
      _ExtentX        =   13494
      _ExtentY        =   926
      Custom          =   $"FrmComposturaXRango.frx":0F14
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   500
      ControlSeparator=   80
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   6600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmComposturaXRango"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim vOpcion As String
Public Codigo As String, Descripcion As String, TipoAdd As String

Private Sub DTPDesde_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub DTPHasta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Load()
dtpFecha.Value = Date
Call BUSCAR
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call BUSCAR
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Load FrmAddAuditoriaLavanderia
    FrmAddAuditoriaLavanderia.sAccion = "I"
    FrmAddAuditoriaLavanderia.dtpFecha = dtpFecha.Value
    FrmAddAuditoriaLavanderia.TxtTipo_Auditor.Text = DevuelveCampo("select tip_trabajador from tg_tipope where flg_default='*'", cCONNECT)
    FrmAddAuditoriaLavanderia.TxtDes_Tipo_Auditor.Text = DevuelveCampo("select des_trabajador from tg_tipope where flg_default='*'", cCONNECT)
    FrmAddAuditoriaLavanderia.TxtFlg_Status.Text = DevuelveCampo("select flg_status_cc from Ti_cc_status where orden=1", cCONNECT)
    FrmAddAuditoriaLavanderia.TxtDes_Status.Text = DevuelveCampo("select descripcion from Ti_cc_status where orden=1", cCONNECT)
    FrmAddAuditoriaLavanderia.Show vbModal
    Set FrmAddAuditoriaLavanderia = Nothing
    Call BUSCAR
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load FrmAddAuditoriaLavanderia
    FrmAddAuditoriaLavanderia.sAccion = "U"
    FrmAddAuditoriaLavanderia.dtpFecha = GridEX1.Value(GridEX1.Columns("Fec_Registro").Index)
    FrmAddAuditoriaLavanderia.TxtSecuencia = GridEX1.Value(GridEX1.Columns("Secuencia").Index)
    FrmAddAuditoriaLavanderia.TxtTipo_Producto = GridEX1.Value(GridEX1.Columns("Tipo_Producto").Index)
    FrmAddAuditoriaLavanderia.TxtDescripcion = GridEX1.Value(GridEX1.Columns("Descripcion").Index)
    FrmAddAuditoriaLavanderia.TxtCod_Maquina_Lavanderia = GridEX1.Value(GridEX1.Columns("Cod_Maquina_lavanderia").Index)
    FrmAddAuditoriaLavanderia.TxtDes_Maquina_Lavanderia = GridEX1.Value(GridEX1.Columns("Des_Maquina_lavanderia").Index)
    FrmAddAuditoriaLavanderia.txtprueba = GridEX1.Value(GridEX1.Columns("cod_Fabrica_Trabajador").Index)
    FrmAddAuditoriaLavanderia.dtpFecha.Enabled = False
    FrmAddAuditoriaLavanderia.TxtTipo_Producto.Enabled = False
    FrmAddAuditoriaLavanderia.TxtDescripcion.Enabled = False
    
    If UCase(GridEX1.Value(GridEX1.Columns("Tipo_Producto").Index)) = "PR" Then
        FrmAddAuditoriaLavanderia.FraPrenda.Visible = True
        FrmAddAuditoriaLavanderia.FraPano.Visible = False
        FrmAddAuditoriaLavanderia.TxtCod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
        FrmAddAuditoriaLavanderia.TxtNom_Fabrica = DevuelveCampo("select nom_fabrica from tg_fabrica where cod_fabrica ='" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "'", cCONNECT)
        FrmAddAuditoriaLavanderia.TxtCod_OrdPro = GridEX1.Value(GridEX1.Columns("np").Index)
        FrmAddAuditoriaLavanderia.TxtCod_Present = GridEX1.Value(GridEX1.Columns("cod_present").Index)
        FrmAddAuditoriaLavanderia.TxtDes_Present = GridEX1.Value(GridEX1.Columns("des_present").Index)
    Else
        FrmAddAuditoriaLavanderia.FraPrenda.Visible = False
        FrmAddAuditoriaLavanderia.FraPano.Visible = True
        FrmAddAuditoriaLavanderia.TxtCo_CodOrdPro = GridEX1.Value(GridEX1.Columns("CO_CODORDPRO").Index)
        FrmAddAuditoriaLavanderia.TxtPartida = GridEX1.Value(GridEX1.Columns("partida").Index)
        FrmAddAuditoriaLavanderia.Txtcod_Tela = GridEX1.Value(GridEX1.Columns("cod_tela").Index)
        FrmAddAuditoriaLavanderia.TxtDes_Tela = GridEX1.Value(GridEX1.Columns("des_tela").Index)
        FrmAddAuditoriaLavanderia.TxtCod_Comb = GridEX1.Value(GridEX1.Columns("cod_comb").Index)
        FrmAddAuditoriaLavanderia.TxtDes_Comb = GridEX1.Value(GridEX1.Columns("des_comb").Index)
        FrmAddAuditoriaLavanderia.TxtCod_Color = GridEX1.Value(GridEX1.Columns("cod_color").Index)
        FrmAddAuditoriaLavanderia.TxtDes_Color = GridEX1.Value(GridEX1.Columns("des_color").Index)
    End If
    FrmAddAuditoriaLavanderia.TxtLote = GridEX1.Value(GridEX1.Columns("Lote").Index)
    FrmAddAuditoriaLavanderia.TxtMuestra = GridEX1.Value(GridEX1.Columns("Muestra").Index)
    FrmAddAuditoriaLavanderia.TxtCod_Motivo = GridEX1.Value(GridEX1.Columns("cod_motivo").Index)
    FrmAddAuditoriaLavanderia.TxtDes_Motivo = GridEX1.Value(GridEX1.Columns("des_motivo").Index)
    FrmAddAuditoriaLavanderia.TxtCantidad = GridEX1.Value(GridEX1.Columns("Can_defectuosa").Index)
    FrmAddAuditoriaLavanderia.TxtFlg_Status = GridEX1.Value(GridEX1.Columns("flg_status_cc").Index)
    FrmAddAuditoriaLavanderia.TxtDes_Status = GridEX1.Value(GridEX1.Columns("des_status").Index)
    FrmAddAuditoriaLavanderia.TxtTipo_Auditor = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
    FrmAddAuditoriaLavanderia.TxtDes_Tipo_Auditor = DevuelveCampo("select des_trabajador from tg_tipope where tip_trabajador ='" & GridEX1.Value(GridEX1.Columns("tip_trabajador").Index) & "'", cCONNECT)
    FrmAddAuditoriaLavanderia.TxtCod_Auditor = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
    FrmAddAuditoriaLavanderia.TxtNombre_Auditor = GridEX1.Value(GridEX1.Columns("Nombre").Index)
    
    FrmAddAuditoriaLavanderia.Show vbModal
    Set FrmAddAuditoriaLavanderia = Nothing
    Call BUSCAR
Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load FrmAddAuditoriaLavanderia
    FrmAddAuditoriaLavanderia.sAccion = "D"
    FrmAddAuditoriaLavanderia.dtpFecha = GridEX1.Value(GridEX1.Columns("Fec_Registro").Index)
    FrmAddAuditoriaLavanderia.TxtSecuencia = GridEX1.Value(GridEX1.Columns("Secuencia").Index)
    FrmAddAuditoriaLavanderia.TxtTipo_Producto = GridEX1.Value(GridEX1.Columns("Tipo_Producto").Index)
    FrmAddAuditoriaLavanderia.TxtDescripcion = GridEX1.Value(GridEX1.Columns("Descripcion").Index)
    FrmAddAuditoriaLavanderia.TxtCod_Maquina_Lavanderia = GridEX1.Value(GridEX1.Columns("Cod_Maquina_lavanderia").Index)
    FrmAddAuditoriaLavanderia.TxtDes_Maquina_Lavanderia = GridEX1.Value(GridEX1.Columns("Des_Maquina_lavanderia").Index)
    FrmAddAuditoriaLavanderia.Frame1.Enabled = False
    If UCase(GridEX1.Value(GridEX1.Columns("Tipo_Producto").Index)) = "PR" Then
        
        FrmAddAuditoriaLavanderia.FraPrenda.Visible = True
        FrmAddAuditoriaLavanderia.FraPano.Visible = False
        FrmAddAuditoriaLavanderia.FraPrenda.Enabled = False
        FrmAddAuditoriaLavanderia.FraPano.Enabled = False
        FrmAddAuditoriaLavanderia.Frame2.Enabled = False
        FrmAddAuditoriaLavanderia.TxtCod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
        FrmAddAuditoriaLavanderia.TxtNom_Fabrica = DevuelveCampo("select nom_fabrica from tg_fabrica where cod_fabrica ='" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "'", cCONNECT)
        FrmAddAuditoriaLavanderia.TxtCod_OrdPro = GridEX1.Value(GridEX1.Columns("np").Index)
        FrmAddAuditoriaLavanderia.TxtCod_Present = GridEX1.Value(GridEX1.Columns("cod_present").Index)
        FrmAddAuditoriaLavanderia.TxtDes_Present = GridEX1.Value(GridEX1.Columns("des_present").Index)
    Else
        FrmAddAuditoriaLavanderia.FraPrenda.Visible = False
        FrmAddAuditoriaLavanderia.FraPano.Visible = True
        FrmAddAuditoriaLavanderia.FraPrenda.Enabled = False
        FrmAddAuditoriaLavanderia.FraPano.Enabled = False
        FrmAddAuditoriaLavanderia.Frame2.Enabled = False
        FrmAddAuditoriaLavanderia.TxtPartida = GridEX1.Value(GridEX1.Columns("partida").Index)
        FrmAddAuditoriaLavanderia.Txtcod_Tela = GridEX1.Value(GridEX1.Columns("cod_tela").Index)
        FrmAddAuditoriaLavanderia.TxtDes_Tela = GridEX1.Value(GridEX1.Columns("des_tela").Index)
        FrmAddAuditoriaLavanderia.TxtCod_Comb = GridEX1.Value(GridEX1.Columns("cod_comb").Index)
        FrmAddAuditoriaLavanderia.TxtDes_Comb = GridEX1.Value(GridEX1.Columns("des_comb").Index)
        FrmAddAuditoriaLavanderia.TxtCod_Color = GridEX1.Value(GridEX1.Columns("cod_color").Index)
        FrmAddAuditoriaLavanderia.TxtDes_Color = GridEX1.Value(GridEX1.Columns("des_color").Index)
    End If
    FrmAddAuditoriaLavanderia.TxtLote = GridEX1.Value(GridEX1.Columns("Lote").Index)
    FrmAddAuditoriaLavanderia.TxtMuestra = GridEX1.Value(GridEX1.Columns("Muestra").Index)
    FrmAddAuditoriaLavanderia.TxtCod_Motivo = GridEX1.Value(GridEX1.Columns("cod_motivo").Index)
    FrmAddAuditoriaLavanderia.TxtDes_Motivo = GridEX1.Value(GridEX1.Columns("des_motivo").Index)
    FrmAddAuditoriaLavanderia.TxtCantidad = GridEX1.Value(GridEX1.Columns("Can_defectuosa").Index)
    FrmAddAuditoriaLavanderia.TxtFlg_Status = GridEX1.Value(GridEX1.Columns("flg_status_cc").Index)
    FrmAddAuditoriaLavanderia.TxtDes_Status = GridEX1.Value(GridEX1.Columns("des_status").Index)
    FrmAddAuditoriaLavanderia.TxtTipo_Auditor = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
    FrmAddAuditoriaLavanderia.TxtDes_Tipo_Auditor = DevuelveCampo("select des_trabajador from tg_tipope where tip_trabajador ='" & GridEX1.Value(GridEX1.Columns("tip_trabajador").Index) & "'", cCONNECT)
    FrmAddAuditoriaLavanderia.TxtCod_Auditor = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
    FrmAddAuditoriaLavanderia.TxtNombre_Auditor = GridEX1.Value(GridEX1.Columns("Nombre").Index)
    
    FrmAddAuditoriaLavanderia.Show vbModal
    Set FrmAddAuditoriaLavanderia = Nothing
    Call BUSCAR
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Call Reporte
Case "RANGO"
    DTPDesde.Value = Date
    DTPHasta.Value = Date
    TxtTipo_Producto.Text = ""
    TxtDescripcion.Text = ""
    FraReporte.Visible = True
    DTPDesde.SetFocus
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
If TxtTipo_Producto.Text = "PR" Then
    Call Reporte2
Else
    Call Reporte1
End If

    FraReporte.Visible = False
Case "SALIR"
    FraReporte.Visible = False
End Select
End Sub

Private Sub OptFecha_Click()
If OptFecha Then
    FraTela.Visible = False
    FraNP.Visible = False
End If
End Sub

Private Sub OptNP_Click()
If OptNP Then
    FraTela.Visible = False
    FraNP.Visible = True
End If
End Sub

Private Sub OptTela_Click()
If OptTela Then
    FraTela.Visible = True
    FraNP.Visible = False
End If
End Sub

Private Sub TxtCod_OrdPro_KeyPress(KeyAscii As Integer)
Dim rstAux As ADODB.Recordset
If KeyAscii = vbKeyReturn Then
    LblDes_EstPro.Tag = ""
    LblDes_EstPro = ""
    
    TxtCod_OrdPro = Format(TxtCod_OrdPro, "00000")
    
    strSQL = "SELECT a.Cod_Fabrica, a.Cod_OrdPro, a.Cod_EstPro, " & _
             "b.Des_EstPro " & _
             "FROM   ES_ORDPRO a, ES_ESTPRO b " & _
             "WHERE  a.Cod_Fabrica = '" & TxtCod_Fabrica & "' " & _
             "AND    a.Cod_OrdPro = '" & TxtCod_OrdPro & "' " & _
             "AND    a.Cod_EstPro = b.Cod_EstPro "
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then
        LblDes_EstPro.Tag = !Cod_EstPro
        LblDes_EstPro = !Des_EstPro
        FunctButt1.SetFocus
    End If
    .Close
    End With
    Set rstAux = Nothing
    KeyAscii = 0
End If
End Sub

Private Sub txtcod_tela_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Txtcod_Tela.Text) = "" Then
        MsgBox ("Sirvase ingresar un codigo de Item")
    Else
        Txtcod_Tela.Text = CompletaCodigo(Trim(Txtcod_Tela.Text), 8, 2)
        strSQL = "SELECT Des_Tela FROM TX_TELA WHERE Cod_Tela='" & Txtcod_Tela.Text & "'"
        TxtDes_Tela.Text = DevuelveCampo(strSQL, cCONNECT)
        FunctButt1.SetFocus
    End If
End If
End Sub

Sub BUSCAR()
On Error GoTo errBuscar
If OptFecha Then
    vOpcion = "1"
ElseIf OptTela Then
    vOpcion = "2"
Else
    vOpcion = "3"
End If

strSQL = "CC_Muestra_Auditoria_Lavanderia '" & vOpcion & "','" & dtpFecha.Value & "','" & Trim(Txtcod_Tela) & "','" & Trim(TxtCod_Fabrica) & "','" & Trim(TxtCod_OrdPro) & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


GridEX1.Columns("Fec_Registro").Width = 1100
GridEX1.Columns("Secuencia").Width = 500
GridEX1.Columns("Tipo_Producto").Width = 0
GridEX1.Columns("Descripcion").Width = 1800
GridEX1.Columns("cod_maquina_lavanderia").Width = 1000
GridEX1.Columns("des_maquina_lavanderia").Width = 1800
GridEX1.Columns("Partida").Width = 800
GridEX1.Columns("cod_tela").Width = 900
GridEX1.Columns("des_tela").Width = 2000
GridEX1.Columns("cod_comb").Width = 700
GridEX1.Columns("cod_color").Width = 800
GridEX1.Columns("des_color").Width = 2000
GridEX1.Columns("cod_fabrica").Width = 0
GridEX1.Columns("np").Width = 800
GridEX1.Columns("des_estpro").Width = 2000
GridEX1.Columns("cod_present").Width = 700
GridEX1.Columns("des_present").Width = 2000

GridEX1.Columns("Lote").Width = 900
GridEX1.Columns("Muestra").Width = 900
GridEX1.Columns("Can_Defectuosa").Width = 800
GridEX1.Columns("Can_Defectuosa").Caption = "Defectos"

GridEX1.Columns("Tip_Trabajador").Width = 600
GridEX1.Columns("cod_trabajador").Width = 800
GridEX1.Columns("Nombre").Width = 2500
GridEX1.Columns("flg_status_cc").Width = 600
GridEX1.Columns("des_status").Width = 1700
GridEX1.Columns("cod_motivo").Width = 800
GridEX1.Columns("des_motivo").Width = 2000

GridEX1.Columns("Secuencia").Caption = "Sec."
GridEX1.Columns("Descripcion").Caption = "Tipo Producto"
GridEX1.Columns("cod_maquina_lavanderia").Caption = "Maquina"
GridEX1.Columns("des_maquina_lavanderia").Caption = "Des. Maquina"
GridEX1.Columns("Tip_Trabajador").Caption = "Tip.Auditor"
GridEX1.Columns("cod_trabajador").Caption = "Cod.Auditor"
GridEX1.Columns("flg_status_cc").Caption = "Status"
GridEX1.Columns("cod_motivo").Caption = "Motivo"
GridEX1.Columns("des_estpro").Caption = "Descripcion"
GridEX1.Columns("cod_present").Caption = "Present"

GridEX1.FrozenColumns = 4
Exit Sub
errBuscar:
    ErrorHandler Err, "Buscar"
End Sub

Public Function CompletaCodigo(CodOrigen As String, longcodfinal As Integer, PosfinalCod As Integer) As String
' CodOrigen     = Es el codigo que sera pasado por parametro
' LongCodFinal  = Es el tamaño del Codigo a devolver
' PosFinalCod   = Es la posicion de la 1era parte del codigo
    Dim Contador As Integer
    CompletaCodigo = Mid(CodOrigen, 1, PosfinalCod)
    For Contador = 1 To longcodfinal - Len(CodOrigen)
        CompletaCodigo = CompletaCodigo & "0"
    Next
    CompletaCodigo = CompletaCodigo & Right(CodOrigen, Len(CodOrigen) - PosfinalCod)
End Function

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

If OptFecha Then
    vOpcion = "1"
ElseIf OptTela Then
    vOpcion = "2"
Else
    vOpcion = "3"
End If

strSQL = "CC_Muestra_Auditoria_Lavanderia '" & vOpcion & "','" & dtpFecha.Value & "','" & Trim(Txtcod_Tela) & "','" & Trim(TxtCod_Fabrica) & "','" & Trim(TxtCod_OrdPro) & "'"

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptAuditoriaLavanderia.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", vOpcion, dtpFecha.Value, Trim(Txtcod_Tela) & "-" & Trim(TxtDes_Tela), Trim(TxtCod_OrdPro) & " - " & LblDes_EstPro.Caption, strSQL, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub


Sub BuscaTipo(tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If tipo = 1 Then
    oTipo.sQuery = "select Tipo_producto as Codigo, Descripcion  from Lv_Tipos_Producto where Tipo_producto like '%" & Trim(TxtTipo_Producto) & "%' order by Tipo_Producto"
ElseIf tipo = 2 Then
    oTipo.sQuery = "select Tipo_producto as Codigo, Descripcion  from Lv_Tipos_Producto where descripcion like '%" & Trim(TxtDescripcion) & "%' order by Descripcion"
End If

oTipo.Caption = "Buscar Tipo Producto"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Codigo").Width = 1400
oTipo.gexLista.Columns("Descripcion").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTipo_Producto.Text = Codigo
    TxtDescripcion.Text = Descripcion
    Codigo = "": Descripcion = "": TipoAdd = ""
    FunctButt3.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub TxtDescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaTipo(2)
End If
End Sub

Private Sub TxtTipo_Producto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaTipo(1)
End If
End Sub

Sub Reporte2()
On Error GoTo ErrorImpresion
Dim oo As Object

strSQL = "exec CC_Muestra_Reporte_Auditoria_Lavanderia_x_Rango_Fechas_Prendas'" & DTPDesde.Value & "','" & DTPHasta.Value & "','" & Trim(TxtTipo_Producto.Text) & "'"

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptAuditoria_Lavanderia_x_Rango_Prendas.XLT"
    'oo.Workbooks.Open vRuta & "\RptLavanderia_Prendas.XLT"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", strSQL, "Del " & DTPDesde.Value & " Al " & DTPHasta.Value, Trim(TxtTipo_Producto) & "-" & Trim(TxtDescripcion), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub
Sub Reporte1()
On Error GoTo ErrorImpresion
Dim oo As Object

strSQL = "exec CC_Muestra_Reporte_Auditoria_Lavanderia_x_Rango_Fechas_Prendas'" & DTPDesde.Value & "','" & DTPHasta.Value & "','" & Trim(TxtTipo_Producto.Text) & "'"

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptAuditoria_Lavanderia_x_Rango_Panos.XLT"
    'oo.Workbooks.Open vRuta & "\RptLavanderia_Prendas.XLT"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", strSQL, "Del " & DTPDesde.Value & " Al " & DTPHasta.Value, Trim(TxtTipo_Producto) & "-" & Trim(TxtDescripcion), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub
Sub Reporte3()
On Error GoTo ErrorImpresion
Dim oo As Object

strSQL = "exec CC_Muestra_Reporte_Auditoria_Lavanderia_x_Rango_Fechas '" & DTPDesde.Value & "','" & DTPHasta.Value & "','" & Trim(TxtTipo_Producto.Text) & "'"

    Set oo = CreateObject("excel.application")
   oo.Workbooks.Open vRuta & "\RptAuditoria_Lavanderia_x_Rango.xlt"
   
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", strSQL, "Del " & DTPDesde.Value & " Al " & DTPHasta.Value, Trim(TxtTipo_Producto) & "-" & Trim(TxtDescripcion), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub
