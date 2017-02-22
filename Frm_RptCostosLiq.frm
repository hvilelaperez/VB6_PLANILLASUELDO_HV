VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_RptCostosLiq 
   Caption         =   "Totales Liquidación por Centro de Costos"
   ClientHeight    =   7485
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12735
   LinkTopic       =   "Form1"
   ScaleHeight     =   7485
   ScaleWidth      =   12735
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   12615
      Begin VB.Frame fraSemana 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   300
         TabIndex        =   15
         Top             =   1050
         Visible         =   0   'False
         Width           =   7245
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   1440
            TabIndex        =   17
            Top             =   240
            Width           =   690
         End
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   3000
            TabIndex        =   16
            Top             =   240
            Width           =   750
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   120
            TabIndex        =   20
            Top             =   285
            Width           =   330
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   2160
            TabIndex        =   19
            Top             =   285
            Width           =   675
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3840
            TabIndex        =   18
            Top             =   240
            Width           =   3225
         End
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   735
         Left            =   120
         TabIndex        =   12
         Top             =   960
         Width           =   7215
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   1440
            TabIndex        =   13
            Top             =   240
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   109707267
            CurrentDate     =   38983
         End
         Begin VB.Label Label2 
            Caption         =   "Año-Mes"
            Height          =   255
            Left            =   120
            TabIndex        =   14
            Top             =   240
            Width           =   615
         End
      End
      Begin VB.TextBox Txt_Codigo 
         Height          =   285
         Left            =   1560
         TabIndex        =   10
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox Txt_Descripcion 
         Height          =   285
         Left            =   2760
         TabIndex        =   9
         Top             =   1800
         Width           =   3135
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1560
         TabIndex        =   8
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2280
         TabIndex        =   7
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2280
         TabIndex        =   6
         Top             =   255
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   5
         Top             =   255
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   11040
         TabIndex        =   11
         Top             =   1080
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   240
         TabIndex        =   23
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   240
         TabIndex        =   22
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   240
         TabIndex        =   21
         Top             =   240
         Width           =   570
      End
   End
   Begin VB.Frame Frame2 
      Height          =   5415
      Left            =   0
      TabIndex        =   2
      Top             =   2040
      Width           =   11055
      Begin GridEX20.GridEX GridEX1 
         Height          =   5175
         Left            =   60
         TabIndex        =   3
         Top             =   120
         Width           =   10935
         _ExtentX        =   19288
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
         Column(1)       =   "Frm_RptCostosLiq.frx":0000
         Column(2)       =   "Frm_RptCostosLiq.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_RptCostosLiq.frx":016C
         FormatStyle(2)  =   "Frm_RptCostosLiq.frx":02A4
         FormatStyle(3)  =   "Frm_RptCostosLiq.frx":0354
         FormatStyle(4)  =   "Frm_RptCostosLiq.frx":0408
         FormatStyle(5)  =   "Frm_RptCostosLiq.frx":04E0
         FormatStyle(6)  =   "Frm_RptCostosLiq.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_RptCostosLiq.frx":0678
      End
   End
   Begin VB.Frame Frame3 
      Height          =   5295
      Left            =   11040
      TabIndex        =   0
      Top             =   2160
      Width           =   1575
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   3510
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   6191
         Custom          =   $"Frm_RptCostosLiq.frx":0850
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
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
Attribute VB_Name = "frm_RptCostosLiq"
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



Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    FunctButt1.SetFocus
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
        Reporte
    Case "AGRUPADO"
        AGRUPADO
    Case "DETALLE"
        If GridEX1.RowCount = 0 Then Exit Sub
        Frm_ShowDetalleLiqui.sTipo = Txt_Tipo
        Frm_ShowDetalleLiqui.nomFabrica = Me.TxtNom_Fabrica
        Frm_ShowDetalleLiqui.sTip_Concepto = GridEX1.Value(GridEX1.Columns("Tip_Concepto").Index)
        Frm_ShowDetalleLiqui.sCod_Concepto = Mid(GridEX1.Value(GridEX1.Columns("Concepto").Index), 2, 2)
        Frm_ShowDetalleLiqui.Ano = GridEX1.Value(GridEX1.Columns("Ano").Index)
        Frm_ShowDetalleLiqui.Mes = GridEX1.Value(GridEX1.Columns("MES").Index)
        Frm_ShowDetalleLiqui.semana = GridEX1.Value(GridEX1.Columns("Semana").Index)
        Frm_ShowDetalleLiqui.sEmpresa = Trim(Txtcod_Fabrica.Text)
        Frm_ShowDetalleLiqui.mostrar
        Frm_ShowDetalleLiqui.Caption = "Concepto :" & GridEX1.Value(GridEX1.Columns("Concepto").Index)
        Frm_ShowDetalleLiqui.Show 1
    Case "VOUCHER"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_Voucher_Contable_Liquidacion.sTipo = Txt_Tipo
            'Frm_Voucher_Contable_Liquidacion.snum_corre = GridEX1.Value(GridEX1.Columns("Num_corre").Index)
            Frm_Voucher_Contable_Liquidacion.Ano = GridEX1.Value(GridEX1.Columns("ANo").Index)
            Frm_Voucher_Contable_Liquidacion.Mes = GridEX1.Value(GridEX1.Columns("MES").Index)
               Frm_Voucher_Contable_Liquidacion.sEmpresa = Trim(Txtcod_Fabrica.Text)
            Frm_Voucher_Contable_Liquidacion.Voucher_Contable
            Frm_Voucher_Contable_Liquidacion.Show 1
    Case "DBF"
        If GridEX1.RowCount = 0 Then Exit Sub
            snumcorre = "0000" & GridEX1.Value(GridEX1.Columns("ANo").Index) & GridEX1.Value(GridEX1.Columns("MES").Index) & "53"
       
        'subdiario calificar
        strSQL = "SELECT isnull(count(*),0) FROM  CN_COMMMESANO WHERE NUM_CORRE = '" & snumcorre & "' and  subdiario ='0004'"
               
        sreg = Trim(DevuelveCampo(strSQL, cCONNECT))
        
        If sreg <> 0 Then
            MsgBox "Ya se Genero El Asiento"
            Exit Sub
        End If
                
        strSQL = "RH_GENERA_VOUCHER_CONTABLE_LIQUIDACION '" & GridEX1.Value(GridEX1.Columns("Ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("MES").Index) & "','" & Txt_Tipo & "','S','" & vusu & "','" & Trim(Txtcod_Fabrica.Text) & "'"
        Call ExecuteSQL(cCONNECT, strSQL)
        
            'snumcorre = "53" & GridEX1.Value(GridEX1.Columns("Año").Index) & GridEX1.Value(GridEX1.Columns("MES").Index) & "0004"
            'Graba_Dbf "Genera_dbf_planilla  '" & snumcorre & "'"

        MsgBox "La Transferencia se Realizo con Exito"
    Case "SALIR"
        Unload Me

End Select
End Sub

Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_CCOSTO(1)
        Else
            Call Me.BUSCA_CCOSTO(3)
        End If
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

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        Txt_Tipo.Text = UCase(Txt_Tipo.Text)
'        If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
'            Fra_Anomes.Visible = False
'            fraSemana.Visible = True
'            txtAnhioSem.SetFocus
'        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
            dtpAnoMes.SetFocus
        
'        End If
        
        
    End If
End Sub
Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and Cod_Fabrica='001'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Descripcion.Text) & "% ' and Cod_Fabrica='001' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla Where  Cod_Fabrica='001' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
                    dtpAnoMes.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Sub BUSCA_CCOSTO(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral
    Dim RS As New ADODB.Recordset
    Set oTipo.oPARENT = Me
    If Tipo = "1" Then
        oTipo.sQuery = "Rh_muestra_CentroCosto_Ano_Mes '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "'"
    Else
         oTipo.sQuery = "Rh_muestra_CentroCosto_Ano_Mes '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "'"
    End If
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        Me.Txt_Codigo = Trim(Codigo)
        Me.Txt_Descripcion = Trim(Descripcion)
        Codigo = ""
        Descripcion = ""
    End If
    Set oTipo = Nothing
    Set RS = Nothing
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
Dim SMES As String
Dim SANO As String
Dim ssemana As String

'If Txt_Tipo = "O" And Txtcod_Fabrica = "001" Then
'    sano = txtAnhioSem
'    SMES = ""
'    SSemana = txtSemana
'Else
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    ssemana = ""
'End If

    strSQL = "Rh_Muestra_Totales_Centro_Costo_Liquidacion '" & Txtcod_Fabrica & "','" & SANO & "','" & SMES & "','" & Txt_Tipo & "','" & Txt_Codigo & "','" & ssemana & "','" & vusu & "'"
    
    Strsql_Agrupado = "Rh_Muestra_Totales_Centro_Costo_Agrupado_Liquidacion '" & Txtcod_Fabrica & "','" & SANO & "','" & SMES & "','" & Txt_Tipo & "','" & Txt_Codigo & "','" & ssemana & "','" & vusu & "'"
    
   ' Strsql = "Rh_Muestra_Totales_Centro_Costo_sufijo '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "','" & Txt_Codigo & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'    GridEX1.FrozenColumns = 6
      
    GridEX1.Columns("Concepto").Width = 3100
    GridEX1.Columns("Concepto").Caption = "Concepto"
    GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cod_CenCost").Width = 0
    GridEX1.Columns("Tip_Concepto").Width = 0
    
    GridEX1.Columns("Cod_CenCost").Width = 0
    GridEX1.Columns("Totales").Width = 0
    
    GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sEmpresa As String
    Set oo = CreateObject("excel.application")
    
    If Txtcod_Fabrica = "002" Then
        sEmpresa = DevuelveCampo("SELECT DES_COMP_EMP FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
        oo.Workbooks.Open vRuta & "\Rpt_Costos_Planilla.XLT"
    End If
    If Txtcod_Fabrica = "001" Then
        sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
        oo.Workbooks.Open vRuta & "\Rpt_Costos_Planilla_Cotton.XLT"
    End If

       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, cCONNECT, sEmpresa
    'oo.Run "reporte", cCONNECT, cadena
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

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        Txt_Tipo.SetFocus
    End If
    
End If

End Sub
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
        Set .oPARENT = Me
                
        
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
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







Private Sub txtSemana_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    FunctButt1.SetFocus
End If

End Sub


Sub AGRUPADO()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim RS As New ADODB.Recordset
Dim sEmpresa As String

    Set oo = CreateObject("excel.application")
    sEmpresa = DevuelveCampo("SELECT DES_COMP_EMP FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    oo.Workbooks.Open App.Path & "\Rpt_Costos_Planilla.XLT"
    
    
    Set RS = GetRecordset(cCONNECT, Strsql_Agrupado)
           
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", RS, cCONNECT, sEmpresa
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub



