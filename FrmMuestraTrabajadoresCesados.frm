VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMuestraTrabajadoresCesados 
   Caption         =   "Trabajadores Cesados Pendientes de Liquidacion"
   ClientHeight    =   7950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13095
   LinkTopic       =   "Form1"
   ScaleHeight     =   7950
   ScaleWidth      =   13095
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   516
      Left            =   4320
      TabIndex        =   6
      Top             =   7320
      Width           =   4992
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"FrmMuestraTrabajadoresCesados.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1230
      Left            =   15
      TabIndex        =   8
      Top             =   -30
      Width           =   13050
      Begin VB.CheckBox chkIncluyeLiquidados 
         Caption         =   "Excluir Trabajadores que laboraron menos de 1 mes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   480
         TabIndex        =   30
         Top             =   900
         Width           =   4830
      End
      Begin VB.CheckBox chkMenosUnMes 
         Caption         =   "Excluir Trabajadores que laboraron menos de 1 mes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   5640
         TabIndex        =   29
         Top             =   600
         Width           =   4830
      End
      Begin VB.CheckBox ChkS 
         Caption         =   "Sólo mostrar aquellos que falten definir Motivo cese"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   600
         Width           =   4830
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   492
         Left            =   11640
         TabIndex        =   5
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTPDesde 
         Height          =   276
         Left            =   6840
         TabIndex        =   2
         Top             =   180
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   476
         _Version        =   393216
         Format          =   157024257
         CurrentDate     =   38972
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1710
         TabIndex        =   1
         Top             =   195
         Width           =   4050
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   990
         MaxLength       =   3
         TabIndex        =   0
         Top             =   195
         Width           =   735
      End
      Begin MSComCtl2.DTPicker DTPHasta 
         Height          =   276
         Left            =   9960
         TabIndex        =   3
         Top             =   160
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   476
         _Version        =   393216
         Format          =   157024257
         CurrentDate     =   38972
      End
      Begin VB.Label Label5 
         Caption         =   "Cese Hasta:"
         Height          =   372
         Left            =   9120
         TabIndex        =   28
         Top             =   120
         Width           =   672
      End
      Begin VB.Label Label1 
         Caption         =   "Cese Desde:"
         Height          =   372
         Left            =   6120
         TabIndex        =   10
         Top             =   120
         Width           =   672
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   165
         TabIndex        =   9
         Top             =   270
         Width           =   570
      End
   End
   Begin VB.Frame Fra_Fecha 
      Caption         =   "Fecha Liquidacion"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1755
      Left            =   2880
      TabIndex        =   20
      Top             =   3120
      Visible         =   0   'False
      Width           =   7365
      Begin MSComCtl2.DTPicker DtFecha 
         Height          =   300
         Left            =   1320
         TabIndex        =   27
         Top             =   720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   157024257
         CurrentDate     =   38973
      End
      Begin VB.TextBox TxtTip_Trabajador1 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1305
         MaxLength       =   1
         TabIndex        =   24
         Top             =   330
         Width           =   420
      End
      Begin VB.TextBox TxtCod_Trabajador1 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1785
         MaxLength       =   4
         TabIndex        =   23
         Top             =   330
         Width           =   780
      End
      Begin VB.TextBox TxtNom_Trabajador1 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2625
         TabIndex        =   22
         Top             =   330
         Width           =   4545
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   510
         Left            =   2040
         TabIndex        =   21
         Top             =   1080
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmMuestraTrabajadoresCesados.frx":0143
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fecha :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   26
         Top             =   720
         Width           =   660
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   25
         Top             =   390
         Width           =   990
      End
   End
   Begin VB.Frame FraActualizar 
      Caption         =   "Actualizar Motivo Cese"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1755
      Left            =   2880
      TabIndex        =   11
      Top             =   3120
      Visible         =   0   'False
      Width           =   7365
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   2505
         TabIndex        =   19
         Top             =   1095
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmMuestraTrabajadoresCesados.frx":01D9
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox Txt_DesMotivo 
         Height          =   285
         Left            =   2100
         TabIndex        =   17
         Top             =   690
         Width           =   5055
      End
      Begin VB.TextBox Txt_CodMotivo 
         Height          =   285
         Left            =   1305
         TabIndex        =   16
         Top             =   690
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2625
         TabIndex        =   14
         Top             =   330
         Width           =   4545
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1785
         MaxLength       =   4
         TabIndex        =   13
         Top             =   330
         Width           =   780
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1305
         MaxLength       =   1
         TabIndex        =   12
         Top             =   330
         Width           =   420
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Motivo Cese"
         Height          =   195
         Left            =   255
         TabIndex        =   18
         Top             =   750
         Width           =   885
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   390
         Width           =   990
      End
   End
   Begin GridEX20.GridEX gexLista 
      Height          =   5895
      Left            =   15
      TabIndex        =   7
      Top             =   1215
      Width           =   13050
      _ExtentX        =   23019
      _ExtentY        =   10398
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "FrmMuestraTrabajadoresCesados.frx":026F
      FormatStyle(2)  =   "FrmMuestraTrabajadoresCesados.frx":03A7
      FormatStyle(3)  =   "FrmMuestraTrabajadoresCesados.frx":0457
      FormatStyle(4)  =   "FrmMuestraTrabajadoresCesados.frx":050B
      FormatStyle(5)  =   "FrmMuestraTrabajadoresCesados.frx":05E3
      FormatStyle(6)  =   "FrmMuestraTrabajadoresCesados.frx":069B
      FormatStyle(7)  =   "FrmMuestraTrabajadoresCesados.frx":077B
      ImageCount      =   0
      PrinterProperties=   "FrmMuestraTrabajadoresCesados.frx":079B
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   840
      Top             =   7320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMuestraTrabajadoresCesados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, Descripcion As String, TipoAdd As String

Private Sub DtFecha_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    FunctButt4.SetFocus
End If
End Sub



Private Sub DTPDesde_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Me.DTPHasta.SetFocus
    End If
End Sub



Private Sub DTPHasta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    Me.FunctButt1.SetFocus
End If
End Sub

Private Sub Form_Load()
DtFecha = Now
DTPDesde.Value = Date
DTPHasta.Value = Date
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt2.FunctionsUser = sSeguridad
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
CARGA_GRID
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACTUALIZAR"
    If gexLista.RowCount = 0 Then Exit Sub
    FraActualizar.Visible = True
    gexLista.Enabled = False
    TxtTip_Trabajador.Text = gexLista.Value(gexLista.Columns("tip_trabajador").Index)
    TxtCod_Trabajador.Text = gexLista.Value(gexLista.Columns("cod_trabajador").Index)
    TxtNom_Trabajador.Text = RTrim(gexLista.Value(gexLista.Columns("nombre_trabajador").Index)) & Space(1) & RTrim(gexLista.Value(Me.gexLista.Columns("apellido_paterno").Index)) & Space(1) & RTrim(gexLista.Value(Me.gexLista.Columns("apellido_materno").Index))
    Txt_CodMotivo.SetFocus
Case "LIQUIDACION"
    If gexLista.RowCount = 0 Then Exit Sub
    TxtTip_Trabajador1.Text = gexLista.Value(gexLista.Columns("tip_trabajador").Index)
    TxtCod_Trabajador1.Text = gexLista.Value(gexLista.Columns("cod_trabajador").Index)
    TxtNom_Trabajador1.Text = RTrim(gexLista.Value(gexLista.Columns("nombre_trabajador").Index)) & Space(1) & RTrim(gexLista.Value(Me.gexLista.Columns("apellido_paterno").Index)) & Space(1) & RTrim(gexLista.Value(Me.gexLista.Columns("apellido_materno").Index))
    Fra_Fecha.Visible = True
    DtFecha.SetFocus
Case "IMPRIMIR"
    Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Actualizar
End Select
gexLista.Enabled = True
TxtTip_Trabajador.Text = ""
TxtCod_Trabajador.Text = ""
TxtNom_Trabajador.Text = ""
Txt_CodMotivo.Text = ""
Txt_DesMotivo.Text = ""
FraActualizar.Visible = False
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Liquidacion
Case "CANCELAR"
    Fra_Fecha.Visible = False
End Select

End Sub

Private Sub Txt_CodMotivo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Me.Txt_CodMotivo.Text) = "" Then
        Call Me.BUSCA_MOTIVO(3)
    Else
        Call Me.BUSCA_MOTIVO(1)
    End If
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
End If
End Sub

Private Sub BuscaFabrica(opcion As Integer)
Dim iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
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
            DTPDesde.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Sub CARGA_GRID()

 
On Error GoTo Fin

strSQL = "EXEC rh_muestra_operarios_cesados_fecha_cc '" & _
          Trim(Txtcod_Fabrica.Text) & "','" & _
          DTPDesde.Value & "','','" & _
          IIf(ChkS, "S", "N") & "','" & _
          vusu & "','" & _
          DTPHasta.Value & "','" & _
          IIf(Me.chkMenosUnMes, "S", "N") & "','" & _
          IIf(Me.chkIncluyeLiquidados, "S", "N") & "'"
          
Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'chkMenosUnMes
gexLista.Columns("tip_trabajador").Width = 400
gexLista.Columns("cod_trabajador").Width = 550
gexLista.Columns("apellido_paterno").Width = 1500
gexLista.Columns("apellido_materno").Width = 1500
gexLista.Columns("nombre_trabajador").Width = 1500
gexLista.Columns("fec_ingreso").Width = 1050
gexLista.Columns("fec_cese").Width = 1050
gexLista.Columns("centro_costo").Width = 1800
gexLista.Columns("motivo_cese").Width = 1800
gexLista.Columns("Prestamo").Width = 800
gexLista.Columns("Fecha_Liquidacion").Width = 1050

gexLista.Columns("tip_trabajador").Caption = "Tipo"
gexLista.Columns("cod_trabajador").Caption = "Codigo"

    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

 

Sub Actualizar()
On Error GoTo errActualizar

strSQL = "rh_actualiza_motivo_cese_trabajador '" & Txtcod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & TxtCod_Trabajador.Text & "','" & Txt_CodMotivo.Text & "','" & vusu & "'"
ExecuteSQL cCONNECT, strSQL

Call CARGA_GRID

Exit Sub
errActualizar:
    MsgBox Err.Description, vbCritical, "Actualizar"
End Sub

Public Sub BUSCA_MOTIVO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
            strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Motivos_Cese_Personal WHERE Cod_Motivo_Cese = '" & Trim(Txt_CodMotivo.Text) & "'"
            Me.Txt_DesMotivo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim RS As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.sQuery = "rh_muestra_motivos_cese_trabajador"
            Else
                oTipo.sQuery = "rh_muestra_motivos_cese_trabajador"
                
            End If
            
            oTipo.Cargar_Datos
            oTipo.DGridLista.Columns(2).Width = 3500
            oTipo.Show 1
            If Codigo <> "" Then
                Me.Txt_CodMotivo = Trim(Codigo)
                Me.Txt_DesMotivo = Trim(Descripcion)
                
            End If
            Set oTipo = Nothing
            Set RS = Nothing
            FunctButt1.SetFocus
               
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA MOTIVO CESE"
End Sub


Sub Liquidacion()
Dim sRows As Integer
Dim smes As String
Dim sano As String
On Error GoTo hand

strSQL = "EXEC Rg_Genrera_Liquidacion_Trabajador '" & Txtcod_Fabrica & "','" & gexLista.Value(gexLista.Columns("tip_trabajador").Index) & "','" & gexLista.Value(gexLista.Columns("Cod_trabajador").Index) & "','" & DtFecha & "','" & vusu & "','" & ComputerName & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Fra_Fecha.Visible = False
          
Exit Sub
hand:
    ErrorHandler Err, "Trabajadores Cesados"
End Sub


Sub Reporte()
Dim sEmpresa As String
Dim RS As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptTraCesadosPendLiq.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", gexLista.ADORecordset, Me.DTPDesde, Me.DTPHasta, IIf(ChkS, "S", "N"), IIf(Me.chkMenosUnMes, "S", "N"), cCONNECT, sEmpresa
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set RS = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub
