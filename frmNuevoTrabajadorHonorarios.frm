VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmNuevoTrabajadorHonorario 
   Caption         =   "Datos del Trabajador"
   ClientHeight    =   2775
   ClientLeft      =   270
   ClientTop       =   330
   ClientWidth     =   13950
   LinkTopic       =   "Form1"
   ScaleHeight     =   2775
   ScaleWidth      =   13950
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   12540
      TabIndex        =   33
      Top             =   2175
      Width           =   1200
   End
   Begin VB.PictureBox FrmMsgNoDeseado 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2610
      Left            =   4800
      ScaleHeight     =   2580
      ScaleWidth      =   5265
      TabIndex        =   26
      Top             =   0
      Visible         =   0   'False
      Width           =   5295
      Begin VB.PictureBox Frm1 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2600
         Left            =   0
         ScaleHeight     =   2565
         ScaleWidth      =   5265
         TabIndex        =   27
         Top             =   0
         Width           =   5300
         Begin VB.CommandButton CmdMsgNoDeseado 
            Caption         =   "&Cerrar"
            Height          =   310
            Left            =   3960
            TabIndex        =   28
            Top             =   2160
            Width           =   1095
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
            Caption         =   "PERSONAL NO DESEADO"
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
            TabIndex        =   32
            Top             =   55
            Width           =   5250
         End
         Begin VB.Image Image1 
            Height          =   1260
            Left            =   240
            Stretch         =   -1  'True
            Top             =   550
            Width           =   1140
         End
         Begin VB.Label Lbl1 
            Alignment       =   2  'Center
            Caption         =   "PROHIBIDO EL INGRESO A PERSONAL NO DESEADO"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   1260
            Index           =   1
            Left            =   1680
            TabIndex        =   31
            Top             =   600
            Width           =   3375
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   1
            X1              =   0
            X2              =   5280
            Y1              =   2040
            Y2              =   2040
         End
         Begin VB.Label LblMsgNoDeseadoNombre 
            Caption         =   "NOMBRE"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000011&
            Height          =   180
            Left            =   80
            TabIndex        =   30
            Top             =   2190
            Width           =   3735
         End
         Begin VB.Label LblMsgNoDeseadoArea 
            Caption         =   "AREA"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000011&
            Height          =   180
            Left            =   80
            TabIndex        =   29
            Top             =   2340
            Width           =   3735
         End
      End
   End
   Begin VB.Frame B 
      Height          =   1395
      Left            =   0
      TabIndex        =   15
      Top             =   480
      Width           =   13875
      Begin VB.TextBox txt_ApTrabajador 
         Height          =   285
         Left            =   1440
         MaxLength       =   20
         TabIndex        =   6
         Top             =   480
         Width           =   2685
      End
      Begin VB.TextBox txt_AmTrabajador 
         Height          =   285
         Left            =   5640
         MaxLength       =   20
         TabIndex        =   7
         Top             =   480
         Width           =   2685
      End
      Begin VB.TextBox txt_NoTrabajador 
         Height          =   285
         Left            =   9660
         MaxLength       =   40
         TabIndex        =   8
         Top             =   480
         Width           =   4065
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1920
         TabIndex        =   1
         Top             =   180
         Width           =   2205
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1440
         MaxLength       =   3
         TabIndex        =   0
         Top             =   180
         Width           =   465
      End
      Begin VB.TextBox Txt_TipoPs 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5640
         TabIndex        =   2
         Text            =   "H"
         Top             =   180
         Width           =   555
      End
      Begin VB.TextBox Txt_DesPs 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6210
         TabIndex        =   3
         Text            =   "DESTAJERO"
         Top             =   180
         Width           =   2115
      End
      Begin VB.TextBox Txt_Numero 
         Height          =   285
         Left            =   4200
         TabIndex        =   11
         Top             =   810
         Width           =   1785
      End
      Begin VB.TextBox Txt_Documento 
         Height          =   285
         Left            =   1920
         TabIndex        =   10
         Top             =   780
         Width           =   2205
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1440
         TabIndex        =   9
         Top             =   780
         Width           =   465
      End
      Begin VB.OptionButton optMasculino 
         Caption         =   "Masculino"
         Height          =   195
         Left            =   11700
         TabIndex        =   4
         Top             =   225
         Width           =   1020
      End
      Begin VB.OptionButton optFemenino 
         Caption         =   "Femenino"
         Height          =   195
         Left            =   12750
         TabIndex        =   5
         Top             =   225
         Width           =   990
      End
      Begin MSComCtl2.DTPicker dtpFechaNacimiento 
         Height          =   285
         Left            =   6900
         TabIndex        =   12
         Top             =   795
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   101908481
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFechaIngreso 
         Height          =   285
         Left            =   9660
         TabIndex        =   13
         Top             =   795
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   101908481
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFechaCese 
         Height          =   285
         Left            =   12090
         TabIndex        =   14
         Top             =   795
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   101908481
         CurrentDate     =   38785
      End
      Begin VB.Label Label57 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Nac."
         Height          =   195
         Left            =   6150
         TabIndex        =   25
         Top             =   840
         Width           =   705
      End
      Begin VB.Label Label56 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Ing."
         Height          =   195
         Left            =   8520
         TabIndex        =   24
         Top             =   840
         Width           =   630
      End
      Begin VB.Label Label55 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Cese."
         Height          =   195
         Left            =   11250
         TabIndex        =   23
         Top             =   840
         Width           =   765
      End
      Begin VB.Label Label53 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Paterno"
         Height          =   195
         Left            =   150
         TabIndex        =   22
         Top             =   525
         Width           =   1155
      End
      Begin VB.Label Label52 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Materno"
         Height          =   195
         Left            =   4200
         TabIndex        =   21
         Top             =   525
         Width           =   1185
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nombres"
         Height          =   195
         Left            =   8520
         TabIndex        =   20
         Top             =   525
         Width           =   630
      End
      Begin VB.Label Label54 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   150
         TabIndex        =   19
         Top             =   225
         Width           =   525
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   4200
         TabIndex        =   18
         Top             =   225
         Width           =   1125
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Documento"
         Height          =   195
         Left            =   150
         TabIndex        =   17
         Top             =   855
         Width           =   1185
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Sexo"
         Height          =   195
         Left            =   11250
         TabIndex        =   16
         Top             =   225
         Width           =   360
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   11280
      TabIndex        =   34
      Top             =   2160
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
Attribute VB_Name = "frmNuevoTrabajadorHonorario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public REQUERIMIENTO As Integer
Public SECUENCIA As Integer

Public CODIGO As String
Public DESCRIPCION As String
Public scod_fabrica As String
'Dim rstAux As ADODB.Recordset
Dim strSQL As String
Public SAfp As String
Public SSnp As String
Public sjub  As String

Public fabrica As String
Public fabrica_desc As String
Dim vCod_costo As String
Public funcionario As String
'----------------------------------------
Dim SctrSalud As String
Dim SctrPension As String
Dim TrabaPensio As String
Dim AfiEps As String
Dim EsSaVi As String
Dim Sindica As String
Dim Discapa As String

Public stip_trabajador As String


Private Sub cmdCerrar_Click()
    fraReingreso.Visible = False
End Sub

Private Sub CmdMsgNoDeseado_Click()
    FrmMsgNoDeseado.Visible = False
End Sub

Private Sub cmdRequerimientosPorCubrir_Click()
    If Len(Trim(Txtcod_Fabrica)) = 0 Then
        MsgBox "No ha seleccionado la fábrica respectiva.....", vbExclamation
        Txtcod_Fabrica.SetFocus
        Exit Sub
    End If
    With frmRequerimientosPorCubrir
        Set .oPARENT = Me
        .cod_fabrica = Txtcod_Fabrica
        .Txtcod_Fabrica = Txtcod_Fabrica: .TxtNom_Fabrica = TxtNom_Fabrica
        .Show 1
        txtNumRequerimiento = REQUERIMIENTO
        txtSecuencia = SECUENCIA
    End With
End Sub

Private Sub Command1_Click()
    Unload Me
End Sub

Private Sub Command2_Click()
    Load frmMantenimientoCategoria
    frmMantenimientoCategoria.Show vbModal
End Sub
Private Sub dtpFec_Termino_Contrato_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode = vbKeyReturn Then
        txtTeleFijo.SetFocus
    End If
End Sub

Private Sub dtpFec_Termino_Contrato_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtTeleFijo.SetFocus
    End If
End Sub

Private Sub dtpFec_Termino_Contrato_KeyPress(KeyAscii As Integer)
    txtTeleFijo.SetFocus
End Sub

Private Sub DTPFechaAfp_CloseUp()
    Txt_CodBanco.SetFocus
End Sub

Private Sub DTPFechaAfp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Txt_CodBanco.SetFocus
    End If
End Sub

Private Sub DTPicker1_CloseUp()
    Txt_Tipo.SetFocus
End Sub

Private Sub DTPicker1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Txt_Tipo.SetFocus
    End If
End Sub

Private Sub dtpFechaCese_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Me.FunctButt1.SetFocus
    End If
End Sub

Private Sub dtpFechaIngreso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Me.dtpFechaCese.SetFocus
    End If
End Sub

Private Sub dtpFechaNacimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Me.dtpFechaIngreso.SetFocus
    End If
End Sub

Private Sub Form_Load()
    FrmMsgNoDeseado.Top = 2400
    FrmMsgNoDeseado.Left = 5040
    FrmMsgNoDeseado.Height = 2610
    FrmMsgNoDeseado.Width = 5310
         
    dtpFechaIngreso = Date
    
    dtpFechaCese = Date
    Me.dtpFechaNacimiento = Date
    dtpFechaCese = ""
    Me.dtpFechaNacimiento = ""
    
    dtpFechaIngresoLinea = ""
    dtpFechaLiquidacion = ""

    '-----------------
    txtCodNacionalidad = "026"
    txtDesNacionalidad = "PERU"
    
    optNoEsSaludVida = True
    optNoSindicalizado = True
    optNoDiscapasitado = True
    optDomiciliadoPaisSi = True
    optNoSctrSalud = False
    optSiSctrSalud = True
    optNoSCTRPension = False
    optSiSCTRPension = True
    optNoTrabajadorPensionista = True
    optNoAfiliadoEps = True
    Option2 = True
    
    txtCodTipoRemuneracion = "1"
    txtDesTipoRemuneracion = "fija"
    txtCodTipoCuenta = "1"
    txtDesTipoCuenta = "Ahorros"
    txtCodClaseTrabajador = "01"
    txtDesClaseTrabajador = "Trabajador"
    
'    'Cbo_Moneda.ListIndex = 6
'    BuscaCombo "SOL", 1, Cbo_Moneda
'    SAfp = "S"
'    SSnp = "N"
'
'    Me.Txt_Adelanto_Quincena = "0"
'    Me.txtMontoCreVtaSaldo = "0"
'    Me.txtCodSituacionEps = "11"
'    Me.txtDesSituacionEps = "ACTIVO O SUBSIDIADO/NO AFILIADO A EPS"
    
    strSQL = "SELECT DBO.RH_Obtiene_Centro_costos_Default('001')"
    Txt_centro = DevuelveCampo(strSQL, cCONNECT)
    
    strSQL = "select Descripcion from Rh_Centros_Costos where Cod_CenCost = '" & Txt_centro & "'  AND cod_fabrica = '001'"
    Txt_Descosto = DevuelveCampo(strSQL, cCONNECT)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            Grabar

        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Unload Me
End Sub

Sub Reporte()
Dim Rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptFichaTrabajador.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume

ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub
  

Private Sub optFemenino_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       txt_ApTrabajador.SetFocus
    End If
End Sub

Private Sub Option1_Click()
    If Option1.Value = True Then
        funcionario = "Si"
    Else
        funcionario = "No"
    End If
End Sub

Private Sub Option2_Click()
    If Option2.Value = True Then
        funcionario = "No"
    Else
        funcionario = "Si"
    End If
End Sub

Private Sub Option3_Click()
    frmTipoPension.Visible = True
End Sub

Private Sub Option4_Click()
    frmTipoPension.Visible = False
End Sub

Private Sub optMasculino_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       txt_ApTrabajador.SetFocus
    End If
End Sub

Private Sub txt_AmTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txt_NoTrabajador.SetFocus
    End If
End Sub

Private Sub txt_ApTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txt_AmTrabajador.SetFocus
    End If
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
                                    
        Case 1, 2, 3:
                    Dim oTipo As New frmBusqGeneral3
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 1 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as Codigo, Descripcion as Descripcion FROM  Rh_Tipo_Planilla WHERE COD_FABRICA = '" & Txtcod_Fabrica & "'"
                    ElseIf Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as Codigo, Descripcion as Descripcion FROM Rh_Tipo_Planilla WHERE COD_FABRICA = '" & Txtcod_Fabrica & "' AND Descripcion LIKE '%" & Trim(Me.Txt_DesPs.Text) & "%' ORDER BY Descripción"
                    ElseIf Tipo = 3 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as Codigo, Descripcion AS Descripcion FROM Rh_Tipo_Planilla WHERE COD_FABRICA = '" & Txtcod_Fabrica & "' AND Tip_Planilla LIKE '%" & Trim(Me.Txt_TipoPs.Text) & "%' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.gexLista.Columns("Codigo").Width = 1400
                    oTipo.gexLista.Columns("Descripcion").Width = 5000
                    
                    If oTipo.gexLista.RowCount > 1 Then
                        oTipo.Show vbModal
                    Else
                        CODIGO = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
                        DESCRIPCION = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
                    End If
                    If CODIGO <> "" Then
                        Me.Txt_TipoPs = Trim(CODIGO)
                        Me.Txt_DesPs = Trim(DESCRIPCION)
                        optMasculino.SetFocus
                    Else
                        Me.Txt_TipoPs = ""
                        Me.Txt_DesPs = ""
                    End If
                    Unload oTipo
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    CODIGO = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub Txt_DesPs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_DesPs.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(1)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(2)
        End If
        If Txt_Tipo.Text <> "" Then
            txtCodTrabajador.SetFocus
        End If
    End If
End Sub

Private Sub Txt_Documento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BUSCA_TIPO (1)
    End If
End Sub
 
Private Sub txt_NoTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Txt_Tipo.SetFocus
    End If
End Sub

Private Sub Txt_Numero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
         dtpFechaNacimiento.SetFocus
        FrmMsgNoDeseado.Visible = ValidaPersonalNoDeseado
        
    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Txt_Tipo = "" Then
          BUSCA_TIPO (1)
        Else
          BUSCA_TIPO (2)
        End If
        Txt_Numero.SetFocus
    End If
End Sub

Private Sub Txt_TipoPs_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
        If Trim(Me.Txt_TipoPs.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(1)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(3)
        End If
        famLineaDeProduccion.Visible = False
        If UCase(Trim(Txt_TipoPs)) = "O" Then famLineaDeProduccion.Visible = True
        If Txt_TipoPs.Text <> "" Then
            txtCodTrabajador.SetFocus
        End If
   End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        
        If Txtcod_Fabrica <> "" Then
            optMasculino.SetFocus
        End If
    End If
End Sub
   
 
Private Sub txtCodTipoTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoTrabajador (1)
    End If
End Sub

Sub Grabar()
Dim sRows As Integer
On Error GoTo hand
Dim sSexo As String
    
    FrmMsgNoDeseado.Visible = ValidaPersonalNoDeseado
    
    If FrmMsgNoDeseado.Visible = True Then Exit Sub
        
    If optMasculino Then
        sSexo = "M"
    ElseIf optFemenino Then
        sSexo = "F"
    Else
        Aviso "Debe definir Sexo del Trabajador. Revisar", 1
        Exit Sub
        sSexo = ""
    End If

    'validamos la caja de texto dni para impedir los puntos y las comas
    For i = 1 To Len(Txt_Numero.Text)
       
         If Mid(Txt_Numero.Text, i, 1) = "." Or Mid(Txt_Numero.Text, i, 1) = "," Then
            MsgBox "El número de documento de identidad  no debe contener puntos ni comas...PORFAVOR VERIFIQUE!", vbExclamation
            Exit Sub
         End If
           
    Next i

'************************************************************************************************************************************************
'==> VALIDACION DEL REQUERIMIENTO
'************************************************************************************************************************************************
Dim iREQUERIMIENTO As Integer
Dim iSECUENCIA     As Integer

    iREQUERIMIENTO = Val(txtNumRequerimiento)
    iSECUENCIA = Val(txtSecuencia)
    
    strSQL = "SELECT FLG_EXIGE_REQUERIMIENTO_PERSONAL_PARA_INCORPORAR FROM TG_CONTROL"
    
    If UCase(DevuelveCampo(strSQL, cCONNECT)) = "S" Then
        If iREQUERIMIENTO = 0 Or iSECUENCIA = 0 Then
            MsgBox "Indique un número de requerimiento y un número de secuencia válido para" & vbNewLine & _
                   "poder realizar el registro....", vbExclamation
            Exit Sub
        End If
    End If
'************************************************************************************************************************************************

    strSQL = "EXEC Rh_Ingresa_Operario '" & Me.Txtcod_Fabrica & "','" & Me.Txt_TipoPs & "','','','" & _
    Me.txt_ApTrabajador & "','" & Me.txt_AmTrabajador & "','" & Me.txt_NoTrabajador & "','','','','','',''," & _
    IIf(IsNull(Me.dtpFechaNacimiento.Value), "Null", "'" & Me.dtpFechaNacimiento.Value & "'") & _
    ",'" & Txt_Tipo & "','" & Txt_Numero & "','','','','','',0,'','','','" & vusu & "',NULL,'" & _
    sSexo & "','" & funcionario & "','','','','','','','','','','','','','','','','','','','','" & _
    "','','','','','','','','','','',0,'','','','" & _
    "'," & IIf(IsNull(Me.dtpFechaIngreso.Value), "Null", "'" & Me.dtpFechaIngreso.Value & "'") & _
    "," & IIf(IsNull(Me.dtpFechaCese.Value), " Null", "'" & Me.dtpFechaCese.Value & "'") & _
    "," & IIf(IsNull(Me.dtpFechaIngreso.Value), "Null", "'" & Me.dtpFechaIngreso.Value & "'") & _
    ",'" & vusu & "', '', '','',NULL, " & CStr(iREQUERIMIENTO) & ", " & CStr(iSECUENCIA) & ",  '" & sjub & "','',''"

    Call ExecuteSQL(cCONNECT, strSQL)
    'MsgBox IIf(IsNull(DTPFechaAfp.Value), "NULL", "'" & DTPFechaAfp.Value & "'")

    If vemp = "03" Then
    
    Else
        sTipo = Txt_TipoPs
        SCODTRAB = txtCodTrabajador
        SCODFRABRICA = Txtcod_Fabrica
        strSQL = "SELECT cod_fotocheck FROM TG_Operario where cod_fabrica= '" & SCODFRABRICA & "' and tip_trabajador='" & sTipo & "' and cod_trabajador= '" & SCODTRAB & "'"
        frmCodigoTrab.TXTBARRA.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    
        frmCodigoTrab.Show 1
    End If

    Unload Me
    Exit Sub
hand:
    ErrorHandler Err, "Sistema De Planillas"
End Sub
Function ValidaPersonalNoDeseado() As Boolean
    Dim rstAux As ADODB.Recordset
    
    If Len(Txt_Numero) = 0 Then ValidaPersonalNoDeseado = False: Exit Function
       
       
    strSQL = "EXEC SP_DATOS_PERSONAL_NO_DESEADO '" & Txt_Numero & "'"
   ' strSQL = "select Cod_Moneda,Nom_Moneda as Descripcion from tg_moneda WHERE Cod_Moneda='XXX'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If Not rstAux.EOF Then
       LblMsgNoDeseadoNombre.Caption = rstAux(0)
       LblMsgNoDeseadoArea.Caption = rstAux(1)
       ValidaPersonalNoDeseado = True
    End If
    Set rstAux = Nothing
End Function



 
   
Private Sub txtDesTipoTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoTrabajador (2)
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        CODIGO = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If CODIGO <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            optMasculino.SetFocus
        End If
    End With
    
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
  

Public Sub BUSCA_TIPO(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset
    If Tipo = 1 Then
        Set oTipo.oPARENT = Me
        
        oTipo.sQuery = "select Cod_TipoDocIde as Codigo, descripcion as Descripcion from Rh_Tipo_Documentos_Identificacion"
        
        oTipo.Caption = "Buscar Tipo de Documento"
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
            Txt_Tipo.Text = CODIGO
            Txt_Documento.Text = DESCRIPCION
            
            CODIGO = "": DESCRIPCION = ""
            
           ' Txt_Autogenerado.SetFocus
        End If
        Unload oTipo
        Set oTipo = Nothing
        Set Rs = Nothing
        
    ElseIf Tipo = 2 Then
            strSQL = "Select descripcion from Rh_Tipo_Documentos_Identificacion where Cod_TipoDocIde='" & Txt_Tipo & "'"
            Txt_Documento.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    End If
End Sub


Public Sub BuscaTipoTrabajador(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oPARENT = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_Tipo_Trabajador as Codigo, Des_tipo_Trabajador as Descripcion from rh_tipoTrabajadores where FLG_SELECCIONABLE='S' and cod_Tipo_Trabajador like '%" & txtCodTipoTrabajador & "%' order by codigo"
    Else
        oTipo.sQuery = "select cod_Tipo_Trabajador as Codigo, Des_tipo_Trabajador as Descripcion from rh_tipoTrabajadores where FLG_SELECCIONABLE='S' and Des_tipo_Trabajador like '%" & txtDesipoTrabajador & "%' order by descripcion"
    End If
    
    oTipo.Caption = "Buscar Tipo Pensión"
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
        txtCodTipoTrabajador.Text = CODIGO
        txtDesTipoTrabajador.Text = DESCRIPCION
        
        CODIGO = "": DESCRIPCION = ""
        
        txtEmail.SetFocus
    Else
        txtCodTipoTrabajador.Text = ""
        txtDesTipoTrabajador.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub
