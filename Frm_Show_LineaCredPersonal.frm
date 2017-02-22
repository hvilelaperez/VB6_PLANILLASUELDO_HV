VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Show_LineaCredPersonal 
   Appearance      =   0  'Flat
   Caption         =   "Linea de Credito de Venta al Personal - InfoSap"
   ClientHeight    =   7320
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12990
   LinkTopic       =   "Form1"
   ScaleHeight     =   7320
   ScaleWidth      =   12990
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox FrmUdp_Credito 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1960
      Left            =   3600
      ScaleHeight     =   1935
      ScaleWidth      =   5625
      TabIndex        =   15
      Top             =   2280
      Visible         =   0   'False
      Width           =   5655
      Begin VB.PictureBox Frm1 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   1950
         Left            =   -10
         ScaleHeight     =   1920
         ScaleWidth      =   5265
         TabIndex        =   16
         Top             =   -10
         Width           =   5300
         Begin VB.TextBox TxtCodigo 
            Height          =   495
            Left            =   4680
            TabIndex        =   23
            Text            =   "Text1"
            Top             =   120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.CommandButton CmdMod_Credito 
            Caption         =   "&Actualizar"
            Height          =   310
            Left            =   2350
            TabIndex        =   22
            Top             =   1440
            Width           =   1335
         End
         Begin VB.TextBox Txt_Monto 
            Alignment       =   1  'Right Justify
            Height          =   310
            Left            =   3840
            TabIndex        =   20
            Text            =   "0"
            Top             =   800
            Width           =   1215
         End
         Begin VB.CommandButton CmdCerrar 
            Caption         =   "&Cerrar"
            Height          =   310
            Left            =   3720
            TabIndex        =   17
            Top             =   1440
            Width           =   1335
         End
         Begin VB.Label LblPersonal 
            AutoSize        =   -1  'True
            Caption         =   "--"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   165
            Left            =   1200
            TabIndex        =   24
            Top             =   495
            Width           =   90
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "INGRESE LA LINEA DE CREDITO :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   165
            Index           =   3
            Left            =   195
            TabIndex        =   21
            Top             =   840
            Width           =   2520
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   0
            X1              =   0
            X2              =   5880
            Y1              =   270
            Y2              =   270
         End
         Begin VB.Label Lbl1 
            Alignment       =   2  'Center
            Caption         =   "MODIFICAR LINEA DE CREDITO DE VENTA"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Index           =   0
            Left            =   0
            TabIndex        =   19
            Top             =   55
            Width           =   5250
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "PERSONAL :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   165
            Index           =   1
            Left            =   195
            TabIndex        =   18
            Top             =   480
            Width           =   915
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   1
            X1              =   0
            X2              =   5280
            Y1              =   1320
            Y2              =   1320
         End
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   3270
      Left            =   11280
      TabIndex        =   4
      Top             =   1320
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   5768
      Custom          =   $"Frm_Show_LineaCredPersonal.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1600
      ControlHeigth   =   490
      ControlSeparator=   60
   End
   Begin VB.Frame Frame2 
      Height          =   5775
      Left            =   0
      TabIndex        =   3
      Top             =   1320
      Width           =   11175
      Begin GridEX20.GridEX GridEX1 
         Height          =   5535
         Left            =   60
         TabIndex        =   5
         Top             =   160
         Width           =   11055
         _ExtentX        =   19500
         _ExtentY        =   9763
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         RowHeight       =   20
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Show_LineaCredPersonal.frx":01FB
         Column(2)       =   "Frm_Show_LineaCredPersonal.frx":02C3
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Show_LineaCredPersonal.frx":0367
         FormatStyle(2)  =   "Frm_Show_LineaCredPersonal.frx":049F
         FormatStyle(3)  =   "Frm_Show_LineaCredPersonal.frx":054F
         FormatStyle(4)  =   "Frm_Show_LineaCredPersonal.frx":0603
         FormatStyle(5)  =   "Frm_Show_LineaCredPersonal.frx":06DB
         FormatStyle(6)  =   "Frm_Show_LineaCredPersonal.frx":0793
         ImageCount      =   0
         PrinterProperties=   "Frm_Show_LineaCredPersonal.frx":0873
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12975
      Begin VB.TextBox Txt_Busqueda_Area 
         Height          =   285
         Left            =   2160
         TabIndex        =   13
         Top             =   645
         Width           =   3465
      End
      Begin VB.TextBox Txt_Codigo_Area 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   12
         Top             =   645
         Width           =   1065
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   6720
         MaxLength       =   1
         TabIndex        =   9
         Top             =   285
         Width           =   420
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   7200
         MaxLength       =   4
         TabIndex        =   8
         Top             =   285
         Width           =   780
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   8040
         TabIndex        =   7
         Top             =   285
         Width           =   3105
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   0
         Top             =   285
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1800
         TabIndex        =   6
         Top             =   285
         Width           =   3825
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   615
         Left            =   11280
         TabIndex        =   2
         Top             =   360
         Width           =   1650
         _ExtentX        =   2910
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1600
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "CAP:"
         Height          =   195
         Left            =   200
         TabIndex        =   14
         Top             =   660
         Width           =   360
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   5835
         TabIndex        =   11
         Top             =   300
         Width           =   810
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   200
         TabIndex        =   10
         Top             =   300
         Width           =   570
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10440
      Top             =   7080
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Show_LineaCredPersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public Opcion As String
Dim rs As New ADODB.Recordset
Dim rposi As Boolean
Dim clave As String

Private Sub CmdCerrar_Click()
    FrmUdp_Credito.Visible = False
End Sub

Private Sub CmdMod_Credito_Click()
On Error GoTo Fin
Dim sTit As String

    If Len(Txt_Monto.Text) = 0 Then Exit Sub
    If CDbl(Txt_Monto.Text) = 0 Then Exit Sub
    If Len(TxtCodigo.Text) = 0 Then Exit Sub
        
    sTit = "Modificar Linea de Credido de Venta de Personal"
    
    If MsgBox("Esta Seguro de Modificar la Linea de Credido de Venta del Personal???", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Adicionar_LineaCredito_Personal 'U','" & _
                                            GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & _
                                            Left(TxtCodigo, 1) & "','" & _
                                            Right(TxtCodigo, 4) & "'," & Txt_Monto.Text & "," & _
                                            "'" & vusu & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    Call CmdCerrar_Click
    Call mostrar
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub

Private Sub Form_Load()
Dim sSeguridad As String

sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad
   
FrmUdp_Credito.Top = 2280
FrmUdp_Credito.Left = 3600
FrmUdp_Credito.Width = 5310
FrmUdp_Credito.Height = 1960
   
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim strSQL As String
    Select Case ActionName
            Case "ADICIONAR"
                Frm_Show_LineaCredPersonal_Add.TxtTip_Trabajador = TxtTip_Trabajador
                Frm_Show_LineaCredPersonal_Add.TxtCod_Trabajador = TxtCod_Trabajador
                Frm_Show_LineaCredPersonal_Add.TxtNom_Trabajador = TxtNom_Trabajador
                Frm_Show_LineaCredPersonal_Add.Txtcod_Fabrica = Txtcod_Fabrica
                Frm_Show_LineaCredPersonal_Add.TxtNom_Fabrica = TxtNom_Fabrica
                Frm_Show_LineaCredPersonal_Add.Show 1
                Set Frm_Show_LineaCredPersonal_Add = Nothing
            Case "MODIFICAR"
                If GridEX1.RowCount = 0 Then Exit Sub
                FrmUdp_Credito.Visible = True
                TxtCodigo.Text = GridEX1.Value(GridEX1.Columns("Codigo").Index)
                LblPersonal.Caption = GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                Txt_Monto.Text = Format(GridEX1.Value(GridEX1.Columns("Monto_Credito").Index), "###0.00")
                Txt_Monto.SelStart = 0: Txt_Monto.SelLength = 50: Txt_Monto.SetFocus
            Case "BAJA"
                If GridEX1.RowCount = 0 Then Exit Sub
                Call Dar_Baja
                Call mostrar
            Case "DETALLE"
                If GridEX1.RowCount = 0 Then Exit Sub
                Frm_Show_LineaCredPersonal_Det.sCod_PerLinCre = GridEX1.Value(GridEX1.Columns("Cod_PerLinCre").Index)
                Frm_Show_LineaCredPersonal_Det.sConsumido_Otros = GridEX1.Value(GridEX1.Columns("Consumido_Otros").Index)
                Frm_Show_LineaCredPersonal_Det.mostrar
                Frm_Show_LineaCredPersonal_Det.Caption = "Detalle Consumo - Personal : " & GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                Frm_Show_LineaCredPersonal_Det.Show 1
            Case "VENTAGRUPO"
                Frm_Show_LineaCredPersonal_Grupo.Txtcod_Fabrica = Txtcod_Fabrica
                Frm_Show_LineaCredPersonal_Grupo.TxtNom_Fabrica = TxtNom_Fabrica
                Frm_Show_LineaCredPersonal_Grupo.Show 1
                Set Frm_Show_LineaCredPersonal_Grupo = Nothing
            Case "SALIR"
                Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            mostrar
    End Select
End Sub

Sub ReporteAplicacion()
Dim sempresas As String
Dim rs As New ADODB.Recordset
Dim oo As Object
Dim strSQL As String

On Error GoTo ErrorImpresion

    strSQL = "SELECT Des_Empresa FROM seg_empresas WHERE Cod_Empresa = '" & vemp & "'"
   sempresas = Trim(DevuelveCampo(strSQL, cSEGURIDAD))

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptAplicacionPlanillaObrerosConf.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", Text1.Text, Text2.Text, sempresas, cCONNECT, lblFecha
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub

Private Sub Txt_Cod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabricaEmpresa 1
    Cbo_Estado.SetFocus
End If
End Sub

Private Sub Txt_Busqueda_Area_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Txt_Busqueda_Area.Text) = "" Then
        Call Busqueda_Area(3)
    Else
        Call Busqueda_Area(2)
    End If
  KeyAscii = 0
End If
End Sub

Private Sub Txt_Codigo_Area_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Txt_Codigo_Area.Text) = "" Then
        Call Busqueda_Area(3)
    Else
        Txt_Codigo_Area.Text = Left(Txt_Codigo_Area & "000000", 6)
        Call Busqueda_Area(1)
    End If
   KeyAscii = 0
End If
End Sub

Private Sub Txt_Monto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        KeyAscii = 0
Else
    Call SoloNumeros(Txt_Monto, KeyAscii, True, 2)
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabrica 1
    TxtTip_Trabajador.SetFocus
End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    Txt_Codigo_Area.SetFocus
End If

End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_fabrica='" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' and tip_trabajador='" & TxtTip_Trabajador & "'"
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


Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
    Txt_Codigo_Area.SetFocus
End If
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
Dim scod_fabrica As String
With GridEX1

    scod_fabrica = Txtcod_Fabrica
        
    strSQL = "Rh_Sm_Muestra_LineaCredito_Personal '" & scod_fabrica & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & Txt_Codigo_Area & "','" & vusu & "'"
    
    Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    .SetFocus
    
    .Columns("Cod_Fabrica").Width = 0
    .Columns("Cod_PerLinCre").Width = 0
          
    .Columns("Codigo").Width = 800
    .Columns("Codigo").Caption = "Codigo"
    .Columns("Codigo").HeaderAlignment = jgexAlignCenter
    .Columns("Codigo").TextAlignment = jgexAlignCenter
    
    
    .Columns("Apellidos_Nombres").Width = 2500
    .Columns("Apellidos_Nombres").Caption = "Apellidos y Nombres"
    .Columns("Apellidos_Nombres").HeaderAlignment = jgexAlignCenter
    .Columns("Apellidos_Nombres").TextAlignment = jgexAlignLeft
    
    .Columns("Fec_Ingreso").Width = 1100
    .Columns("Fec_Ingreso").Caption = "Fecha Ing"
    .Columns("Fec_Ingreso").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Ingreso").TextAlignment = jgexAlignCenter
        
    .Columns("Fec_Cese").Width = 1100
    .Columns("Fec_Cese").Caption = "Fecha Cese"
    .Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Cese").TextAlignment = jgexAlignCenter
    
    .Columns("Monto_Credito").Width = 1100
    .Columns("Monto_Credito").Caption = "Linea Credito"
    .Columns("Monto_Credito").HeaderAlignment = jgexAlignCenter
    .Columns("Monto_Credito").TextAlignment = jgexAlignRight
    
    .Columns("Disponible").Width = 1000
    .Columns("Disponible").Caption = "Disponible"
    .Columns("Disponible").HeaderAlignment = jgexAlignCenter
    .Columns("Disponible").TextAlignment = jgexAlignRight
    
    .Columns("Estado").Width = 1100
    .Columns("Estado").Caption = "Estado"
    .Columns("Estado").HeaderAlignment = jgexAlignCenter
    .Columns("Estado").TextAlignment = jgexAlignCenter
    
    .Columns("Fec_Registro").Width = 1050
    .Columns("Fec_Registro").Caption = "Fecha Reg"
    .Columns("Fec_Registro").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Registro").TextAlignment = jgexAlignCenter
    
    .Columns("Usu_Registro").Width = 1100
    .Columns("Usu_Registro").Caption = "Usuario Reg"
    .Columns("Usu_Registro").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Registro").TextAlignment = jgexAlignCenter
    
    .Columns("Fec_Modificacion").Width = 1050
    .Columns("Fec_Modificacion").Caption = "Fecha Mod"
    .Columns("Fec_Modificacion").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Modificacion").TextAlignment = jgexAlignCenter
    
    .Columns("Usu_Modificacion").Width = 1100
    .Columns("Usu_Modificacion").Caption = "Usuario Mod"
    .Columns("Usu_Modificacion").HeaderAlignment = jgexAlignCenter
    .Columns("Usu_Modificacion").TextAlignment = jgexAlignCenter
    
    .Columns("Consumido_Int").Width = 1200
    .Columns("Consumido_Int").Caption = "Consumo Vent.Int"
    .Columns("Consumido_Int").HeaderAlignment = jgexAlignCenter
    .Columns("Consumido_Int").TextAlignment = jgexAlignRight
    
    .Columns("Consumido_Otros").Width = 1200
    .Columns("Consumido_Otros").Caption = "Consumo Otros"
    .Columns("Consumido_Otros").HeaderAlignment = jgexAlignCenter
    .Columns("Consumido_Otros").TextAlignment = jgexAlignRight
    
    .Columns("Monto_Credito").Format = "#,##0.00"
    .Columns("Disponible").Format = "#,##0.00"
    
    .Columns("Consumido_Int").Format = "#,##0.00"
    .Columns("Consumido_Otros").Format = "#,##0.00"
     
    Exit Sub
Fin:
        MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End With
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtTip_Trabajador = UCase(TxtTip_Trabajador)
    TxtCod_Trabajador.SetFocus
End If
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim estado As String
Dim sRuta_Logo As String
    
    sRuta_Logo = DevuelveCampo("SELECT RUTA_LOGO = ISNULL(RUTA_LOGO,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rpt_Cuenta_Corriente.XLT"
    
    If Opt_Estado Then
        estado = Cbo_Estado
    Else
        estado = ""
    End If
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, estado, sRuta_Logo
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_Empresa WHERE "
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

Private Sub BuscaFabrica_f(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_Empresa WHERE "
    Text4 = Trim(Text4)
    Text3 = Trim(Text3)
    sField = Text4
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Text4 & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & Text3 & "%'"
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
            Text4 = rstAux!cod_fabrica
            Text3 = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Text4.Enabled = False
                Text3.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub BuscaFabricaEmpresa(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_Empresa WHERE "
    Txt_Cod_Fabrica = Trim(Txt_Cod_Fabrica)
    Txt_Nomfabrica = Trim(Txt_Nomfabrica)
    sField = Txt_Cod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txt_Cod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & Txt_Nomfabrica & "%'"
    End Select
    
    Txt_Cod_Fabrica = ""
    Txt_Nomfabrica = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Cod_Fabrica = rstAux!cod_fabrica
            Txt_Nomfabrica = rstAux!Nom_Fabrica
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

Sub Busqueda_Area(Tipo As Integer)
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me


    If Tipo = 1 Then
    
    oTipo.sQuery = "EXEC cc_muestra_Areas_Trabajo '" & Tipo & "','" & Trim(Txt_Codigo_Area.Text) & "',''"
    
    ElseIf Tipo = 2 Then
    
    oTipo.sQuery = "EXEC cc_muestra_Areas_Trabajo '" & Tipo & "','','" & Trim(Txt_Busqueda_Area.Text) & "'"
    
    Else
    
    oTipo.sQuery = "EXEC cc_muestra_Areas_Trabajo '" & Tipo & "','',''"
    
    End If

oTipo.Caption = "Buscar Areas"
oTipo.Cargar_Datos
oTipo.Show 1


If Trim(Codigo) <> "" Then
    Txt_Codigo_Area.Text = Codigo
    Txt_Busqueda_Area.Text = Descripcion
    Codigo = "": Descripcion = ""
    FunctButt2.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Sub Grabar()
Dim strSQL As String
On Error GoTo hand

sTit = "Desea Cambiar De Status"

If MsgBox("Desea Cambiar De Status Al Prestamo", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub

strSQL = "EXEC Rh_Prestamo_Personal_Cambio_Estatus '" & GridEX1.Value(GridEX1.Columns("CoD_FABRICA").Index) & "','" & _
                                                        Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1) & "','" & _
                                                        Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4) & "','" & _
                                                        GridEX1.Value(GridEX1.Columns("SEC").Index) & "','" & _
                                                        vusu & "'"

Call ExecuteSQL(cCONNECT, strSQL)
Exit Sub
hand:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Cambio Estatus"
End Sub

Private Sub Dar_Baja()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Dar de Baja Linea de Credido de Venta de Personal"
    
    If MsgBox("Esta Seguro de Dar de Baja Linea de Credido de Venta del Personal???", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Adicionar_LineaCredito_Personal 'D','" & _
                                            GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & _
                                            Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & _
                                            Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "',0," & _
                                            "'" & vusu & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    Call mostrar
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub

