VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_RptCostosEspec 
   Caption         =   "Totales por Centro De Costo - Aportaciones Especificas"
   ClientHeight    =   7095
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12150
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   12150
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   5385
      Left            =   10680
      TabIndex        =   4
      Top             =   1680
      Width           =   1452
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   3210
         Left            =   60
         TabIndex        =   5
         Top             =   150
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   5662
         Custom          =   $"Frm_RptCostosEspec.frx":0000
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1250
         ControlHeigth   =   620
         ControlSeparator=   20
      End
   End
   Begin VB.Frame Frame2 
      Height          =   5385
      Left            =   0
      TabIndex        =   2
      Top             =   1680
      Width           =   10695
      Begin GridEX20.GridEX GridEX1 
         Height          =   5175
         Left            =   30
         TabIndex        =   3
         Top             =   120
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   9128
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_RptCostosEspec.frx":0197
         Column(2)       =   "Frm_RptCostosEspec.frx":025F
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_RptCostosEspec.frx":0303
         FormatStyle(2)  =   "Frm_RptCostosEspec.frx":043B
         FormatStyle(3)  =   "Frm_RptCostosEspec.frx":04EB
         FormatStyle(4)  =   "Frm_RptCostosEspec.frx":059F
         FormatStyle(5)  =   "Frm_RptCostosEspec.frx":0677
         FormatStyle(6)  =   "Frm_RptCostosEspec.frx":072F
         ImageCount      =   0
         PrinterProperties=   "Frm_RptCostosEspec.frx":080F
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12135
      Begin VB.TextBox txtCodConcepto 
         Height          =   288
         Left            =   1800
         TabIndex        =   11
         Top             =   1035
         Width           =   612
      End
      Begin VB.TextBox txtDesConcepto 
         Height          =   288
         Left            =   2400
         TabIndex        =   10
         Top             =   1035
         Width           =   3252
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   615
         Left            =   10560
         TabIndex        =   1
         Top             =   600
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
      Begin VB.Frame Fra_Anomes 
         Height          =   612
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   5535
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   1800
            TabIndex        =   7
            Top             =   210
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   60293123
            CurrentDate     =   38983
         End
         Begin VB.Label Label2 
            Caption         =   "Año-Mes Contable:"
            Height          =   255
            Left            =   120
            TabIndex        =   8
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Label Label6 
         Caption         =   "Concepto: "
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   1575
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RptCostosEspec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public snumcorre As String
Public strSQL As String
Public Strsql_Agrupado As String
Public sreg As Integer
Public sgrati As String
Dim temp As Integer

Private Sub chk_Grati_Click()
If chk_Grati.Value = 0 Then
    sgrati = "N"
End If
If chk_Grati.Value = 1 Then
sgrati = "S"
End If
End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    txtCodConcepto.SetFocus
End If
End Sub

Private Sub dtpMensual_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        txtCodConcepto.SetFocus
    End If
End Sub

Private Sub Form_Load()
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt2.FunctionsUser = sSeguridad
dtpAnoMes.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
mostrar
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Reporte_excel
    Case "REPORTASEG"
        Reporte_Aseguradora
    Case "VOUCHER"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_Voucher_Contable.grati = sgrati
            Frm_Voucher_Contable.STIPO = Txt_Tipo
            Frm_Voucher_Contable.Ano = Format(dtpAnoMes, "yyyy")
            Frm_Voucher_Contable.Mes = Format(dtpAnoMes, "mm")
            Frm_Voucher_Contable.sConcepto = txtCodConcepto
'            Frm_Voucher_Contable.sEmpresa = Trim(Txtcod_Fabrica.Text)
            Frm_Voucher_Contable.sClase = "E"
            Frm_Voucher_Contable.Voucher_Contable
            Frm_Voucher_Contable.Show 1
    Case "DBF"
        If GridEX1.RowCount = 0 Then Exit Sub
        
        strSQL = "SELECT isnull(count(*),0) FROM  CN_COMMMESANO WHERE NUM_CORRE = '" & snumcorre & "'"
               
        sreg = Trim(DevuelveCampo(strSQL, cCONNECT))
        
        If sreg <> 0 Then
            MsgBox "Ya se Genero El Asiento"
            Exit Sub
        End If
        Dim Ano As String
        Dim Mes As String
        Dim sConcepto As String
        
        Ano = Format(dtpAnoMes, "yyyy")
        Mes = Format(dtpAnoMes, "mm")
        sConcepto = txtCodConcepto.Text
            
        strSQL = "RH_GENERA_VOUCHER_CONTABLE_APORTES_PATRONALES_SCRT_VIDA_LEY '" & Ano & "','" & Mes & "','S','" & vusu & "','" & sConcepto & "'"
        Call ExecuteSQL(cCONNECT, strSQL)
        MsgBox "La Transferencia se Realizo con Exito"
    Case "SALIR"
        Unload Me

End Select
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
Dim SMES As String
Dim SANO As String
Dim ssemana As String

    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")

    strSQL = "Rh_Muestra_Totales_Centro_Costo_APORTACIONES '" & _
              SANO & "','" & _
              SMES & "','" & _
              txtCodConcepto & "','" & _
              vusu & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("cod_cencost").Width = 0
    GridEX1.Columns("Des_Cencost").Width = 3100
    GridEX1.Columns("Des_Cencost").Caption = "Descripcion"
    GridEX1.Columns("Des_Cencost").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("Nom_formato").Visible = False

Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Reporte_excel()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sLogo As String
Dim vConcepto As String
Dim vPeriodo As String

vConcepto = txtCodConcepto.Text & " " & txtDesConcepto.Text
vPeriodo = Format(dtpAnoMes, "yyyy") & "-" & Format(dtpAnoMes, "mm")
sLogo = DevuelveCampo("SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA = '" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\Rpt_CostosEspec.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", sLogo, GridEX1.ADORecordset, vConcepto, vPeriodo
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    txtSemana.SetFocus
End If
End Sub


Private Sub txtCodConcepto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodConcepto.Text) = "" Then
            Call Me.BuscaConcepto(3)
        Else
            Call Me.BuscaConcepto(1)
        End If
    End If
End Sub

Sub Reporte_Aseguradora()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sEmpresa As String
Dim SMES As String
Dim SANO As String
Dim vConcepto As String

    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    vConcepto = Trim(txtCodConcepto.Text)

    sEmpresa = DevuelveCampo("SELECT DES_COMP_EMP FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open vRuta & "\" & Trim(Me.GridEX1.Value(Me.GridEX1.Columns("Nom_formato").Index))

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", cCONNECT, sEmpresa, SANO, SMES, vusu, vConcepto
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub


Public Sub BuscaConcepto(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "RH_MUESTRA_APORTACIONES_ESPECIFICAS "
    Me.txtCodConcepto = Trim(txtCodConcepto)
    Me.txtDesConcepto = Trim(txtDesConcepto)

    Select Case opcion
    Case 1: strSQL = strSQL & "'" & Trim(txtCodConcepto.Text) & "'"
    Case 3: strSQL = strSQL
    End Select
    
    txtCodConcepto = ""
    txtDesConcepto = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("Cod_Concepto").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Descripcion").Index)
        End If
        
        If Codigo <> "" Then
            txtCodConcepto = RTrim(Codigo)
            txtDesConcepto = RTrim(Descripcion)
            FunctButt1.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
