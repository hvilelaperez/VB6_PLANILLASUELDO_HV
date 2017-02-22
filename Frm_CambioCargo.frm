VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_CambioCargo 
   Caption         =   "Cambio de Cargo / Categoria Incentivo"
   ClientHeight    =   1770
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6075
   LinkTopic       =   "Form1"
   ScaleHeight     =   1770
   ScaleWidth      =   6075
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Salir"
      Height          =   510
      Left            =   2970
      TabIndex        =   5
      Top             =   1110
      Width           =   1245
   End
   Begin VB.Frame Frame11 
      Height          =   915
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   5835
      Begin VB.ComboBox cboCategoria 
         Height          =   315
         Left            =   1290
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   540
         Width           =   2235
      End
      Begin VB.TextBox Txt_Codcargo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1290
         TabIndex        =   3
         Top             =   165
         Width           =   465
      End
      Begin VB.TextBox Txt_Cargo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1770
         TabIndex        =   2
         Top             =   165
         Width           =   3645
      End
      Begin VB.CommandButton cmdBuscarCargo 
         Caption         =   "..."
         Height          =   270
         Left            =   5430
         TabIndex        =   1
         Tag             =   "..."
         Top             =   165
         Width           =   300
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Categoria :"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   570
         Width           =   765
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Cargo"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   210
         Width           =   420
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   6
      Top             =   1110
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   900
      Custom          =   "0~0~GRABAR~Verdadero~Verdadero~Grabar~0~0~1~~0~Falso~Falso~Grabar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_CambioCargo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo      As String
Public Descripcion As String
Public TipoAdd     As String
Public strSQL As String
Dim sOpcion As String
Public Scod_via As String
Public Sdes_via As String
Public Snombre_domicilio As String
Public Snumero_domicilio  As String
Public Sinterior_domicilio  As String
Public Scod_zona  As String
Public Sdes_zona  As String
Public Snom_zona_domicilio  As String
Public Sreferencia_domicilio  As String
Public Scod_ubigeo1  As String
Public Sdes_ubigeo1  As String
Public strCod_Fabrica As String, strDes_Fabrica As String
Public strTip_Trabajador As String
Public strCod_Trabajador As String
Public sTCodigo_Area As String
Public blnCancel As Boolean



Private Sub Form_Load()
'Dim sSeguridad  As String
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'FunctButt1.FunctionsUser = sSeguridad
Call CARGA_COMBOS
End Sub

Public Sub CARGA_COMBOS()
    strSQL = "SELECT Des_Categoria + SPACE(100)+ Cod_categoria FROM Cf_Cat_Trabajador"
    Call LlenaCombo(Me.cboCategoria, strSQL, cCONNECT)
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GRABAR"
        Grabar
End Select
End Sub

Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC Rh_up_Trabajador_Cargo '" & strCod_Fabrica & "','" & strTip_Trabajador & "','" & strCod_Trabajador & _
"','" & Trim(Txt_Codcargo.Text) & "', '" & Right(Me.cboCategoria.Text, 1) & "'"

Call ExecuteSQL(cCONNECT, strSQL)
blnCancel = False

Unload Me
          
Exit Sub
hand:
    ErrorHandler err, "Sistema De Planillas"
End Sub


Private Sub Command1_Click()
blnCancel = True
Unload Me
End Sub

Private Sub Txt_Codcargo_KeyPress(KeyAscii As Integer)
' If KeyAscii = 13 Then
'    Call BuscaCargo(1)
' End If
If KeyAscii = 13 Then
        If Trim(sTCodigo_Area) <> "" Then
             Call BuscaCargo(1)
        Else
            MsgBox "Primero debe ingresar el Area Cap", vbCritical, "Atención"
        End If
End If

End Sub

Private Sub Txt_Cargo_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then
'    BuscaCargo (2)
'End If

  If KeyAscii = 13 Then
        If Trim(sTCodigo_Area) <> "" Then
            BuscaCargo (2)
        Else
            MsgBox "Primero debe ingresar el Area Cap", vbCritical, "Atención"
        End If
    End If
    
End Sub

Public Sub BuscaCargo(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset


    Set oTipo.oPARENT = Me
    
'    If Tipo = 1 Then
'        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION where cod_Ocupacion like '%" & Trim(Txt_Codcargo.Text) & "%' and cod_fabrica='" & strCod_Fabrica & "' order by Codigo"
'        'oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION"
'        Else
'        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION where Des_Ocupacion like '%" & Trim(Txt_Cargo.Text) & "%' and cod_fabrica='" & strCod_Fabrica & "' order by Descripcion"
'    End If

     If Tipo = 1 Then
        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION " _
        & " where Flg_Estado='A' and cod_Ocupacion like '%" & Trim(Txt_Codcargo.Text) & "%' and " _
        & " cod_fabrica='" & strCod_Fabrica & "' and Cod_Ocupacion In (select RH_Cod_Puesto from RH_CAP_CUADRO_ASIGNACION where RH_Cod_Area='" & Trim(sTCodigo_Area) & "') " _
        & " order by Codigo"
        
        'oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION"
        Else
        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION " _
        & " where Flg_Estado='A' and Des_Ocupacion like '%" & Trim(Txt_Cargo.Text) & "%' and " _
        & " cod_fabrica='" & strCod_Fabrica & "' and Cod_Ocupacion In (select RH_Cod_Puesto from RH_CAP_CUADRO_ASIGNACION where RH_Cod_Area='" & Trim(sTCodigo_Area) & "') " _
        & " order by Descripcion"
    End If
    
    oTipo.Caption = "Buscar Cargo"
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
        Txt_Codcargo.Text = Codigo
        Txt_Cargo.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
        FunctButt1.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Private Sub cmdBuscarCargo_Click()
Load Frm_Cargos_Trabajadores
Frm_Cargos_Trabajadores.txtFabrica.Text = strCod_Fabrica
Frm_Cargos_Trabajadores.txtFabrica_Descripcion.Text = strDes_Fabrica
 Frm_Cargos_Trabajadores.Show vbModal
End Sub

