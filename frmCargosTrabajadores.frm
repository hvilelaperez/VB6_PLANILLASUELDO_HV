VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Cargos_Trabajadores 
   Caption         =   "Mantenimiento de cargos"
   ClientHeight    =   7725
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8055
   LinkTopic       =   "Form1"
   ScaleHeight     =   7725
   ScaleWidth      =   8055
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtFabrica_Descripcion 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2130
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   270
      Width           =   2265
   End
   Begin VB.TextBox txtFabrica 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1305
      Locked          =   -1  'True
      MaxLength       =   3
      TabIndex        =   0
      Top             =   285
      Width           =   735
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   240
      TabIndex        =   4
      Top             =   4680
      Width           =   7740
      Begin VB.TextBox txtDescSistemaExterno 
         Height          =   285
         Left            =   2370
         TabIndex        =   20
         Top             =   1920
         Width           =   5085
      End
      Begin VB.CheckBox chkModalidadFormativa 
         Caption         =   "Modalidad Formativa"
         Height          =   252
         Left            =   120
         TabIndex        =   18
         Top             =   1440
         Width           =   1932
      End
      Begin VB.Frame fraModalidadFormativa 
         Height          =   552
         Left            =   2280
         TabIndex        =   15
         Top             =   1260
         Width           =   5172
         Begin VB.TextBox txtDesModalidadFormativa 
            Height          =   285
            Left            =   720
            TabIndex        =   17
            Top             =   180
            Width           =   4332
         End
         Begin VB.TextBox txtCodModalidadFormativa 
            Height          =   285
            Left            =   120
            TabIndex        =   16
            Top             =   180
            Width           =   612
         End
      End
      Begin VB.TextBox txtCodOcupacionRTPS 
         Height          =   285
         Left            =   1080
         TabIndex        =   14
         Top             =   960
         Width           =   1335
      End
      Begin VB.TextBox txtDesOcupacionRTPS 
         Height          =   285
         Left            =   2400
         TabIndex        =   12
         Top             =   960
         Width           =   5085
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   285
         Left            =   1080
         TabIndex        =   6
         Top             =   600
         Width           =   6405
      End
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   1065
         TabIndex        =   5
         Top             =   285
         Width           =   630
      End
      Begin VB.TextBox txtCodSistemaExterno 
         Height          =   285
         Left            =   1050
         TabIndex        =   19
         Top             =   1920
         Width           =   1335
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cod Sist. Ext."
         Height          =   195
         Left            =   90
         TabIndex        =   21
         Top             =   1950
         Width           =   945
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Des.RTPS"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   990
         Width           =   765
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   135
         TabIndex        =   8
         Top             =   680
         Width           =   840
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   345
         Width           =   495
      End
   End
   Begin VB.Frame fraCargos 
      Caption         =   "Cargos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3705
      Left            =   156
      TabIndex        =   2
      Top             =   795
      Width           =   7848
      Begin GridEX20.GridEX gexCargos 
         Height          =   3348
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   7572
         _ExtentX        =   13361
         _ExtentY        =   5900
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
         Column(1)       =   "frmCargosTrabajadores.frx":0000
         Column(2)       =   "frmCargosTrabajadores.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCargosTrabajadores.frx":016C
         FormatStyle(2)  =   "frmCargosTrabajadores.frx":02A4
         FormatStyle(3)  =   "frmCargosTrabajadores.frx":0354
         FormatStyle(4)  =   "frmCargosTrabajadores.frx":0408
         FormatStyle(5)  =   "frmCargosTrabajadores.frx":04E0
         FormatStyle(6)  =   "frmCargosTrabajadores.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmCargosTrabajadores.frx":0678
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   2040
      TabIndex        =   9
      Top             =   7140
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmCargosTrabajadores.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin FunctionsButtons.FunctButt FBBuscar 
      Height          =   555
      Left            =   6720
      TabIndex        =   11
      Top             =   120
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
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Fabrica:"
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
      Left            =   330
      TabIndex        =   10
      Top             =   315
      Width           =   705
   End
End
Attribute VB_Name = "Frm_Cargos_Trabajadores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Stipo As String
Public strSQL As String
Public sql As String
Public CODIGO As String
Public DESCRIPCION As String
Public insercion_codigo As String
Public insercion_descripcion As String

Private Sub chkModalidadFormativa_Click()
If chkModalidadFormativa.Value = 0 Then
    fraModalidadFormativa.Visible = False
Else
    fraModalidadFormativa.Visible = True
End If
    Me.txtCodModalidadFormativa = ""
    Me.txtDesModalidadFormativa = ""
End Sub

Private Sub FBBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Screen.MousePointer = 11

strSQL = "AS_Muestra_Ocupacion '" & txtFabrica.Text & "'"

Set gexCargos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

gexCargos.Columns("Cod_ocupacion").Width = 1110
gexCargos.Columns("Descripcion").Width = 3300

Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
'Frm_ManteTrabajadores.Txt_Codcargo.Text = insercion_codigo
'Frm_ManteTrabajadores.Txt_Cargo.Text = insercion_descripcion
End Sub

Private Sub txtCodModalidadFormativa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodModalidadFormativa.Text) = "" Then
            Call Me.BuscaModalidadFormativa(3)
        Else
            Call Me.BuscaModalidadFormativa(1)
        End If
    End If
End Sub

Private Sub txtCodSistemaExterno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaCodigoSistemaExterno 1
    If txtFabrica <> "" Then
            Me.MantFunc1.SetFocus
    End If
End If
End Sub

Private Sub txtDescSistemaExterno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaCodigoSistemaExterno 2
    If txtFabrica <> "" Then
            Me.MantFunc1.SetFocus
    End If
End If
End Sub
Private Sub txtCodOcupacionRTPS_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaCodigoRTPS 1
    If txtFabrica <> "" Then
            Me.txtCodSistemaExterno.SetFocus
    End If
End If

End Sub

Private Sub txtDesModalidadFormativa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtDesModalidadFormativa.Text) = "" Then
            Call Me.BuscaModalidadFormativa(3)
        Else
            Call Me.BuscaModalidadFormativa(2)
        End If
    End If
End Sub

Private Sub txtDesOcupacionRTPS_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaCodigoRTPS 2
    If txtFabrica <> "" Then
            Me.MantFunc1.SetFocus
    End If
End If
End Sub


Public Sub BuscaCodigoRTPS(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset



    Set oTipo.oPARENT = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select COD_OCUPACION_RTPS as Codigo, DESCRIPCION as Descripcion from tb_ocupacion  where COD_OCUPACION_RTPS like '%" & txtCodOcupacionRTPS & "%' order by codigo"
    Else
        oTipo.sQuery = "select COD_OCUPACION_RTPS as Codigo, DESCRIPCION as Descripcion from tb_ocupacion where DESCRIPCION like '%" & txtDesOcupacionRTPS & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Ocupacion RPTS"
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        CODIGO = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        DESCRIPCION = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(CODIGO) <> "" Then
        txtCodOcupacionRTPS.Text = CODIGO
        txtDesOcupacionRTPS.Text = DESCRIPCION
        
        CODIGO = "": DESCRIPCION = ""
        
        txtCodOcupacionRTPS.SetFocus
    Else
        txtCodOcupacionRTPS.Text = ""
        txtDesOcupacionRTPS.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub


Public Sub BuscaCodigoSistemaExterno(ByVal Tipo As Integer)

Dim oTipo As New frmBusqGeneral3

Dim Rs As New ADODB.Recordset
Dim strTabla As String

If txtFabrica.Text = "001" Then
    strTabla = "vasist..m_cargo"
Else
    strTabla = "vasist_hialpesa..m_cargo"
End If


    Set oTipo.oPARENT = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select intIdCargo as Codigo, vchDescripcion as Descripcion from " & strTabla & " where intIdCargo like '" & txtCodSistemaExterno.Text & "%' order by intIdCargo"
    Else
        oTipo.sQuery = "select intIdCargo as Codigo, vchDescripcion as Descripcion from " & strTabla & "  where vchDescripcion like '%" & txtDescSistemaExterno.Text & "%' order by vchDescripcion"
    End If
    
    oTipo.Caption = "Buscar Cod Sistema Externo"
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        CODIGO = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        DESCRIPCION = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(CODIGO) <> "" Then
        txtCodSistemaExterno.Text = CODIGO
        txtDescSistemaExterno.Text = DESCRIPCION
        
        CODIGO = "": DESCRIPCION = ""
        
        Me.MantFunc1.SetFocus
    Else
        txtCodSistemaExterno.Text = ""
        txtDesOcupacionRTPS.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub


Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    Me.txtCodOcupacionRTPS.SetFocus
    SelectionText Me.txtCodOcupacionRTPS
 End If
End Sub


Private Sub txtFabrica_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then
'    KeyAscii = 0
'    BuscaFabrica
'    If txtFabrica <> "" Then
'        FBBuscar.SetFocus
'    End If
'End If
End Sub

'Private Sub BuscaFabrica()
'Dim sField As String, iRows As Long
'Dim rstAux As ADODB.Recordset
'
'    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
'    txtFabrica = Trim(txtFabrica)
'    txtFabrica_Descripcion = Trim(txtFabrica_Descripcion)
'    sField = txtFabrica
'
'
'    strSQL = strSQL & "Cod_Fabrica like '%" & txtFabrica & "%'"
'
'    txtFabrica = ""
'    txtFabrica_Descripcion = ""
'
'    With frmBusqGeneral
'        Set .oParent = Me
'        .sQuery = strSQL
'        .Cargar_Datos
'
'        Codigo = ".."
'        iRows = .DGridLista.RowCount
'        Set rstAux = .DGridLista.ADORecordset
'        If rstAux.RecordCount > 1 Then .Show vbModal
'
'        If Codigo <> "" And rstAux.RecordCount > 0 Then
'            txtFabrica = rstAux!Cod_Fabrica
'            txtFabrica_Descripcion = rstAux!Nom_Fabrica
'        End If
'    End With
'    Unload frmBusqGeneral
'    Set frmBusqGeneral = Nothing
'    rstAux.Close
'    Set rstAux = Nothing
'End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Dim ELIMINAR As Integer
    Dim vRow As Long
    Select Case ActionName
        Case "ADICIONAR"
            Stipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            txtDescripcion.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            Stipo = "U"
            Call HABILITA_DATOS
            txtDescripcion.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("øEsta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "CombinaciÛn-Detalle")
            If ELIMINAR = vbYes Then
                Stipo = "D"
                Call Salvar_Datos
                Call CARGA_GRID
                Stipo = ""
            End If
        Case "GRABAR"
            Call Salvar_Datos
            Call CARGA_GRID
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            Stipo = ""
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            Stipo = ""
         Case "SALIR"
            Unload Me
      End Select
End Sub

Public Sub LIMPIA_DATOS()
    Me.txtCodigo.Text = ""
    Me.txtDescripcion.Text = ""
    Me.txtCodOcupacionRTPS.Text = ""
    Me.txtDesOcupacionRTPS = ""
    Me.txtCodSistemaExterno = ""
    Me.txtDescSistemaExterno = ""
End Sub

Public Sub HABILITA_DATOS()
    If Stipo = "I" Then
        Me.txtCodigo.Enabled = False
    End If
    Me.txtDescripcion.Enabled = True
    Me.txtCodOcupacionRTPS.Enabled = True
    Me.txtDesOcupacionRTPS.Enabled = True
    Me.chkModalidadFormativa.Enabled = True
       
    Me.txtCodModalidadFormativa.Enabled = True
    Me.txtDesModalidadFormativa.Enabled = True
    Me.txtCodSistemaExterno.Enabled = True
    Me.txtDescSistemaExterno.Enabled = True
    
End Sub

Public Sub INHABILITA_DATOS()
    Me.txtCodigo.Enabled = False
    Me.txtDescripcion.Enabled = False
    Me.txtCodOcupacionRTPS.Enabled = False
    Me.txtDesOcupacionRTPS.Enabled = False
    Me.chkModalidadFormativa.Enabled = False
    
    Me.txtCodModalidadFormativa.Enabled = False
    Me.txtDesModalidadFormativa.Enabled = False
    Me.txtCodSistemaExterno.Enabled = False
    Me.txtDescSistemaExterno.Enabled = False
    
End Sub

Sub Salvar_Datos()
    Dim strSQL As String
    On Error GoTo Salvar_DatosErr
    Dim sCodSistemaExterno As Integer
 
    If txtCodSistemaExterno.Text = "" Then
        sCodSistemaExterno = 0
    Else
        sCodSistemaExterno = txtCodSistemaExterno.Text
    End If
    
    strSQL = "EXEC AS_Man_CARGOS '" & Stipo & "','" & Trim(txtFabrica.Text) & "','" & Trim(txtCodigo.Text) & "','" & Trim(txtDescripcion.Text) & "','" & Me.txtCodOcupacionRTPS & "','" & IIf(Me.chkModalidadFormativa, "S", "N") & "','" & Me.txtCodModalidadFormativa & "'," & sCodSistemaExterno & ", '" & vusu & "'"
      
    txtCodigo.Text = DevuelveCampo(strSQL, cCONNECT)

'    Dim amensaje As New clsMessages
'    amensaje.Codigo = CodeMsg.kMESSAGE_INF_DATA_SAVE
'    Informa "", amensaje
    
    insercion_codigo = txtCodigo.Text
    insercion_descripcion = txtDescripcion.Text
    
    Exit Sub
Salvar_DatosErr:
    ErrorHandler err, "Salvar_Datos"
    
End Sub

Sub CARGA_GRID()
    
    strSQL = "EXEC AS_Muestra_Ocupacion '" & txtFabrica.Text & "'"
    
    Set gexCargos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    SetGeneralGridEX gexCargos, 0, 1
    
    If Me.gexCargos.RowCount > 0 Then
        Call CARGA_DATOS
    End If
End Sub

Public Sub CARGA_DATOS()
On Error Resume Next
    If Me.gexCargos.RowCount > 0 Then
        Me.txtCodigo.Text = gexCargos.Value(gexCargos.Columns("cod_ocupacion").Index)
        Me.txtDescripcion.Text = gexCargos.Value(gexCargos.Columns("Descripcion").Index)
        Me.txtCodOcupacionRTPS.Text = RTrim(gexCargos.Value(gexCargos.Columns("Cod_ocupacion_rtps").Index))
        Me.txtDesOcupacionRTPS.Text = RTrim(gexCargos.Value(gexCargos.Columns("Des_ocupacion_rtps").Index))
        If gexCargos.Value(gexCargos.Columns("Flg_Modalidad_Formativa").Index) = "S" Then
            Me.chkModalidadFormativa.Value = 1
            Me.fraModalidadFormativa.Visible = True
            Me.txtCodModalidadFormativa = gexCargos.Value(gexCargos.Columns("Cod_Mod_Formativa").Index)
            Me.txtDesModalidadFormativa = gexCargos.Value(gexCargos.Columns("Des_mod_Formativa").Index)
        Else
            Me.chkModalidadFormativa.Value = 0
            Me.fraModalidadFormativa.Visible = False
        End If
        Me.txtCodSistemaExterno.Text = RTrim(gexCargos.Value(gexCargos.Columns("IdCargo_Sistema_Exterrno").Index))
        Me.txtDescSistemaExterno.Text = RTrim(gexCargos.Value(gexCargos.Columns("vchDescripcion").Index))
    End If
End Sub

Private Sub Form_Load()
    Call INHABILITA_DATOS
    Call CARGA_GRID
    fraModalidadFormativa.Visible = False
    
End Sub

Private Sub gexCargos_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call CARGA_DATOS
End Sub



Public Sub BuscaModalidadFormativa(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_Mod_Formativa) as 'Codigo' , RTRIM(Des_Mod_Formativa) AS 'DescripciÛn' FROM tg_modalidadFormativa WHERE "
    Me.txtCodModalidadFormativa = Trim(txtCodModalidadFormativa)
    Me.txtDesModalidadFormativa = Trim(txtDesModalidadFormativa)

    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_Mod_Formativa   like '%" & Trim(txtCodModalidadFormativa.Text) & "%'  "
    Case 2: strSQL = strSQL & " Des_Mod_Formativa  like '%" & Trim(txtDesModalidadFormativa.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Mod_Formativa) as 'Codigo' , RTRIM(Des_Mod_Formativa) AS 'DescripciÛn' FROM tg_modalidadFormativa  "
    End Select
    
    
    txtCodModalidadFormativa = ""
    txtDesModalidadFormativa = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        CODIGO = ""
        DESCRIPCION = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If CODIGO <> "" Then
            txtCodModalidadFormativa = RTrim(CODIGO)
            txtDesModalidadFormativa = RTrim(DESCRIPCION)
            txtCodSistemaExterno.SetFocus
        End If

    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
