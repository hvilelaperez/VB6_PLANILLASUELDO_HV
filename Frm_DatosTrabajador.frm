VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.ocx"
Begin VB.Form Frm_DatosTrabajador 
   Caption         =   "Datos Generales de Trabajadores"
   ClientHeight    =   7935
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   12240
   LinkTopic       =   "Form1"
   ScaleHeight     =   7935
   ScaleWidth      =   12240
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   22
      Top             =   120
      Width           =   11775
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   3240
         TabIndex        =   36
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   3960
         TabIndex        =   35
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   3960
         TabIndex        =   34
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3240
         MaxLength       =   3
         TabIndex        =   0
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   4200
         TabIndex        =   32
         Top             =   1320
         Width           =   3495
      End
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   3240
         MaxLength       =   5
         TabIndex        =   31
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   4515
         TabIndex        =   30
         Top             =   975
         Width           =   3105
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   3675
         MaxLength       =   4
         TabIndex        =   29
         Top             =   975
         Width           =   780
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   3240
         MaxLength       =   1
         TabIndex        =   28
         Top             =   975
         Width           =   420
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Planilla"
         Height          =   255
         Left            =   120
         TabIndex        =   27
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Centro Costo"
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   1200
         Width           =   1455
      End
      Begin VB.CheckBox Chk_Cesados 
         Caption         =   "Cesados"
         Height          =   255
         Left            =   8160
         TabIndex        =   24
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox Txt_Cantidad 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   10920
         TabIndex        =   23
         Top             =   240
         Width           =   615
      End
      Begin FunctionsButtons.FunctButt FunctButtX 
         Height          =   495
         Left            =   10320
         TabIndex        =   33
         Top             =   720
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
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   1920
         TabIndex        =   41
         Top             =   600
         Width           =   1125
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   1920
         TabIndex        =   40
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label2 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   1920
         TabIndex        =   39
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   1920
         TabIndex        =   38
         Top             =   960
         Width           =   810
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nº Trabajadores"
         Height          =   195
         Left            =   9600
         TabIndex        =   37
         Top             =   240
         Width           =   1155
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5655
      Left            =   120
      TabIndex        =   1
      Top             =   2040
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   9975
      _Version        =   393216
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   520
      TabCaption(0)   =   "Datos Personales"
      TabPicture(0)   =   "Frm_DatosTrabajador.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FunctButt1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "GridEX1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Estudios Realizados"
      TabPicture(1)   =   "Frm_DatosTrabajador.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FunctButt3"
      Tab(1).Control(1)=   "GridEX3"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Otros Estudios"
      TabPicture(2)   =   "Frm_DatosTrabajador.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FunctButt8"
      Tab(2).Control(1)=   "GridEX4"
      Tab(2).ControlCount=   2
      TabCaption(3)   =   "Experiencia Laboral"
      TabPicture(3)   =   "Frm_DatosTrabajador.frx":0054
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "FunctButt9"
      Tab(3).Control(1)=   "GridEX5"
      Tab(3).ControlCount=   2
      TabCaption(4)   =   "Documentacion Adjunta"
      TabPicture(4)   =   "Frm_DatosTrabajador.frx":0070
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "FunctButt2"
      Tab(4).Control(0).Enabled=   0   'False
      Tab(4).Control(1)=   "Frame2"
      Tab(4).Control(1).Enabled=   0   'False
      Tab(4).ControlCount=   2
      Begin VB.Frame Frame2 
         Height          =   3495
         Left            =   -74520
         TabIndex        =   9
         Top             =   720
         Width           =   10455
         Begin VB.CheckBox Check12 
            Caption         =   "EVALUACION PSICOLOGICA"
            Height          =   375
            Left            =   5400
            TabIndex        =   21
            Top             =   2760
            Width           =   3975
         End
         Begin VB.CheckBox Check11 
            Caption         =   "EXAMEN MEDICO"
            Height          =   375
            Left            =   5400
            TabIndex        =   20
            Top             =   2280
            Width           =   3735
         End
         Begin VB.CheckBox Check10 
            Caption         =   "CERTIFICADOS DE TRABAJO"
            Height          =   255
            Left            =   5400
            TabIndex        =   19
            Top             =   1920
            Width           =   3735
         End
         Begin VB.CheckBox Check9 
            Caption         =   "PARTIDA DE NAC. HIJOS ORIGINAL"
            Height          =   375
            Left            =   5400
            TabIndex        =   18
            Top             =   1440
            Width           =   4215
         End
         Begin VB.CheckBox Check8 
            Caption         =   "FOTOCOPIA DE BREVETE"
            Height          =   375
            Left            =   5400
            TabIndex        =   17
            Top             =   960
            Width           =   4455
         End
         Begin VB.CheckBox Check7 
            Caption         =   "FOTOCOPIA DE LIBRETA MILITAR"
            Height          =   255
            Left            =   5400
            TabIndex        =   16
            Top             =   600
            Width           =   4455
         End
         Begin VB.CheckBox Check6 
            Caption         =   "FOTOCOPIA DE DNI"
            Height          =   375
            Left            =   480
            TabIndex        =   15
            Top             =   2760
            Width           =   5055
         End
         Begin VB.CheckBox Check5 
            Caption         =   "CERTIFICADO DE SALUD (MINISTERIO DE SALUD)"
            Height          =   495
            Left            =   480
            TabIndex        =   14
            Top             =   2280
            Width           =   4335
         End
         Begin VB.CheckBox Check4 
            Caption         =   "CERTIFICADO DE ANTECEDENTES JUDICIALES"
            Height          =   255
            Left            =   480
            TabIndex        =   13
            Top             =   1920
            Width           =   4335
         End
         Begin VB.CheckBox Check3 
            Caption         =   "CERTIFICADO DE ANTECEDENTES PENALES"
            Height          =   375
            Left            =   480
            TabIndex        =   12
            Top             =   1440
            Width           =   4215
         End
         Begin VB.CheckBox Check2 
            Caption         =   "CERTIFICADO DOMICILIARIO"
            Height          =   375
            Left            =   480
            TabIndex        =   11
            Top             =   960
            Width           =   4095
         End
         Begin VB.CheckBox Check1 
            Caption         =   "CERTIFICADO DE CONDUCTA EXCP. POR P.N.P"
            Height          =   255
            Left            =   480
            TabIndex        =   10
            Top             =   600
            Width           =   4455
         End
      End
      Begin GridEX20.GridEX GridEX3 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   2
         Top             =   600
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   7435
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_DatosTrabajador.frx":008C
         Column(2)       =   "Frm_DatosTrabajador.frx":0154
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_DatosTrabajador.frx":01F8
         FormatStyle(2)  =   "Frm_DatosTrabajador.frx":0330
         FormatStyle(3)  =   "Frm_DatosTrabajador.frx":03E0
         FormatStyle(4)  =   "Frm_DatosTrabajador.frx":0494
         FormatStyle(5)  =   "Frm_DatosTrabajador.frx":056C
         FormatStyle(6)  =   "Frm_DatosTrabajador.frx":0624
         ImageCount      =   0
         PrinterProperties=   "Frm_DatosTrabajador.frx":0704
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4215
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   7435
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_DatosTrabajador.frx":08DC
         Column(2)       =   "Frm_DatosTrabajador.frx":09A4
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_DatosTrabajador.frx":0A48
         FormatStyle(2)  =   "Frm_DatosTrabajador.frx":0B80
         FormatStyle(3)  =   "Frm_DatosTrabajador.frx":0C30
         FormatStyle(4)  =   "Frm_DatosTrabajador.frx":0CE4
         FormatStyle(5)  =   "Frm_DatosTrabajador.frx":0DBC
         FormatStyle(6)  =   "Frm_DatosTrabajador.frx":0E74
         ImageCount      =   0
         PrinterProperties=   "Frm_DatosTrabajador.frx":0F54
      End
      Begin GridEX20.GridEX GridEX4 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   4
         Top             =   600
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   7435
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_DatosTrabajador.frx":112C
         Column(2)       =   "Frm_DatosTrabajador.frx":11F4
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_DatosTrabajador.frx":1298
         FormatStyle(2)  =   "Frm_DatosTrabajador.frx":13D0
         FormatStyle(3)  =   "Frm_DatosTrabajador.frx":1480
         FormatStyle(4)  =   "Frm_DatosTrabajador.frx":1534
         FormatStyle(5)  =   "Frm_DatosTrabajador.frx":160C
         FormatStyle(6)  =   "Frm_DatosTrabajador.frx":16C4
         ImageCount      =   0
         PrinterProperties=   "Frm_DatosTrabajador.frx":17A4
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   -74880
         TabIndex        =   5
         Top             =   4920
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"Frm_DatosTrabajador.frx":197C
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin FunctionsButtons.FunctButt FunctButt8 
         Height          =   510
         Left            =   -74880
         TabIndex        =   6
         Top             =   4920
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"Frm_DatosTrabajador.frx":1AA8
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin GridEX20.GridEX GridEX5 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   7
         Top             =   600
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   7435
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_DatosTrabajador.frx":1BD4
         Column(2)       =   "Frm_DatosTrabajador.frx":1C9C
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_DatosTrabajador.frx":1D40
         FormatStyle(2)  =   "Frm_DatosTrabajador.frx":1E78
         FormatStyle(3)  =   "Frm_DatosTrabajador.frx":1F28
         FormatStyle(4)  =   "Frm_DatosTrabajador.frx":1FDC
         FormatStyle(5)  =   "Frm_DatosTrabajador.frx":20B4
         FormatStyle(6)  =   "Frm_DatosTrabajador.frx":216C
         ImageCount      =   0
         PrinterProperties=   "Frm_DatosTrabajador.frx":224C
      End
      Begin FunctionsButtons.FunctButt FunctButt9 
         Height          =   510
         Left            =   -74880
         TabIndex        =   8
         Top             =   4920
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"Frm_DatosTrabajador.frx":2424
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   120
         TabIndex        =   42
         Top             =   4920
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   900
         Custom          =   $"Frm_DatosTrabajador.frx":2550
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   -74520
         TabIndex        =   43
         Top             =   4680
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_DatosTrabajador.frx":262A
         Orientacion     =   0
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
      Top             =   8160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_DatosTrabajador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sopcion As String
Public stip_Trabajador  As String
Public scod_trabajador  As String
Public TipoAdd As String
Public strSQL As String

Public Codigo As String
Public Descripcion As String

Private Sub Command1_Click()
'Select Case ActionName
'    Case "GRABAR"
'        Salvar_DatosF
'        Unload Me
'    Case "SALIR"
'        Unload Me
'End Select
End Sub

Private Sub Command2_Click()
    Unload Me
End Sub

Private Sub Form_Load()
sopcion = "1"
'mostrar


'Me.Label9.Visible = False
'Me.TxtTip_Trabajador.Visible = False
'Me.TxtNom_Trabajador.Visible = False
'Me.TxtCod_Trabajador.Visible = False
''Txtcod_Fabrica.TabIndex = 0
'Txtcod_Fabrica.SetFocus

End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "rh_Muestra_Trabajadores '" & sopcion & "','" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Txt_Centro & "','" & vusu & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & IIf(Chk_Cesados, "S", "N") & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.SetFocus
    GridEX1.Columns("Cod_Fabrica").Width = 0
    
    'GridEX1.Columns("Tip_Trabajador").Width = 500
    GridEX1.Columns("Codigo").Width = 1000
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "MODIFICAR"
'    If GridEX1.RowCount = 0 Then Exit Sub
'    'Dim frmModDatAdicc As New frmModificarDatosPersonales
'    Dim Rs As ADODB.Recordset
'    strSQL = "exec rh_Muestra_Datos_Adicionales_Trabajador '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "'"
'    Set Rs = GetRecordset(cCONNECT, strSQL)
'
'    frmModificarDatosPersonales.cod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
'    frmModificarDatosPersonales.Tip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
'    frmModificarDatosPersonales.Cod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
'
'    If Rs.RecordCount > 0 Then
'        'If Not IsNull(rs!Fec_Caducidad) Then frmModificarDatosPersonales.dtpFecCadDni = rs!Fec_Caducidad
'        frmModificarDatosPersonales.dtpFecCadDni = RTrim(Rs!Fec_Caducidad)
'        frmModificarDatosPersonales.txtLibretaMilitar = Rs!Libreta_Militar
'
'        If Rs!Flg_Servicio_Militar = "S" Then
'            frmModificarDatosPersonales.chkServicioMilitar.Value = 1
'            frmModificarDatosPersonales.frmServicioMilitar.Visible = True
'            frmModificarDatosPersonales.txtInstitucion = Rs!institucion
'            frmModificarDatosPersonales.txtUnidadBatallon = Rs!Unidad_Batallon
'            frmModificarDatosPersonales.txtClaseObtenida = Rs!Clase_Obtenida
'        End If
'
'        If Rs!Flg_Brevete = "S" Then
'            frmModificarDatosPersonales.chkBrevete.Value = 1
'            frmModificarDatosPersonales.frmBrevete.Visible = True
'            frmModificarDatosPersonales.txtNroBrevete = Rs!N_Brevete
'            frmModificarDatosPersonales.txtCategoriaBrevete = Rs!Categoria
'            frmModificarDatosPersonales.dtpFecVigenciaBrevete = RTrim(Rs!Fec_Vigencia)
'        End If
'
'        If Rs!Flg_Parientes_NoDirecto_EnEmpresa = "S" Then
'            frmModificarDatosPersonales.chkParNoDire = 1
'            frmModificarDatosPersonales.frmParNoDire.Visible = True
'            frmModificarDatosPersonales.txtNombrePar1 = Rs!ParND1_Nombre
'            frmModificarDatosPersonales.txtParentescoPar1 = Rs!ParND1_Parentesco
'            frmModificarDatosPersonales.Txt_DesAreaTraPar1 = Rs!ParND1_AreaTrabajo
'            frmModificarDatosPersonales.txtNombrePar2 = Rs!ParND2_Nombre
'            frmModificarDatosPersonales.txtParentescoPar2 = Rs!ParND2_Parentesco
'            frmModificarDatosPersonales.Txt_DesAreaTraPar2 = Rs!ParND2_AreaTrabajo
'
'
'        End If
'
'        frmModificarDatosPersonales.txtCasillero = Rs!casillero
'        frmModificarDatosPersonales.txtTallaCamisa = Rs!Talla_Camisa
'        frmModificarDatosPersonales.txtTallaPantalon = Rs!Talla_Pantalon
'        frmModificarDatosPersonales.txtTallaZapatos = Rs!Talla_Zapatos
'        frmModificarDatosPersonales.txtGrupoSanguineo = Rs!Grupo_Sanguinero
'    End If
'    frmModificarDatosPersonales.Show 1
'    Set frmModificarDatosPersonales = Nothing
Case "IMPRIMIR"
        ReporteF
Case "SALIR"
    Unload Me
End Select

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GRABAR"
        Salvar_DatosF
    Case "SALIR"
        Unload Me
End Select
End Sub





Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim Sec As String
Dim fnuevo As Boolean
Select Case ActionName
     
    Case "ADICIONAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Dim frMantEst As New frmMantenimientoEstudiosRealizados
        frMantEst.sCod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
        frMantEst.stip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
        frMantEst.Txt_Codigo_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
        frMantEst.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        frMantEst.Caption = "Adicionar Estudio Realizado"
        frMantEst.sopcion = "I"
        frMantEst.Show 1
        Set frMantEst = Nothing
        Estudios_Realizados

    Case "MODIFICAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Dim frMantEstM As New frmMantenimientoEstudiosRealizados
        frMantEstM.sCod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
        frMantEstM.stip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
        frMantEstM.Txt_Codigo_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
        frMantEstM.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        frMantEstM.txtCodNivelEstudio = GridEX3.Value(GridEX3.Columns("Cod_Nivel").Index)
        frMantEstM.txtDesNivelEstudio = GridEX3.Value(GridEX3.Columns("Des_Nivel").Index)
        
        frMantEstM.TxtCod_Institucion = GridEX3.Value(GridEX3.Columns("Cod_InsEdu").Index)
        frMantEstM.TxtDes_Institucion = GridEX3.Value(GridEX3.Columns("Des_Institucion").Index)
        
        frMantEstM.TxtCod_Carrera = GridEX3.Value(GridEX3.Columns("Cod_Carrera").Index)
        frMantEstM.TxtDes_Carrera = GridEX3.Value(GridEX3.Columns("Des_Carrera").Index)

        frMantEstM.Sec = GridEX3.Value(GridEX3.Columns("Sec").Index)
        
        frMantEstM.Caption = "Modificar Estudio Realizado"
        frMantEstM.sopcion = "U"
 
        frMantEstM.DtpAño_Egreso = "01/01/" & GridEX3.Value(GridEX3.Columns("Ano_Egreso").Index)
        frMantEstM.ChkIndicadorIE.Value = IIf(GridEX3.Value(GridEX3.Columns("FLg_Indicador_IE_Completa_Peru").Index) = "S", 1, 0)
 
        frMantEstM.Show 1
        Set frMantEstM = Nothing
        Sec = GridEX3.Value(GridEX3.Columns("Sec").Index)
        Estudios_Realizados
        fnuevo = GridEX3.Find(GridEX3.Columns("Sec").Index, jgexGreaterThanOrEqualTo, Sec)
        
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If GridEX3.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar este Estudio", vbYesNo + vbInformation, "IMPORTANTE") = vbYes Then
        strSQL = "EXEC Rh_Actualiza_Estudios_Realizados '" & _
                    "D" & "','" & _
                    GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & _
                    Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & _
                    Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & _
                    GridEX3.Value(GridEX3.Columns("Sec").Index) & "','" & _
                    GridEX3.Value(GridEX3.Columns("cod_Nivel").Index) & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "'"
            ExecuteSQL cCONNECT, strSQL
            MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
       End If
       
       Estudios_Realizados
    Case "SALIR"
       Unload Me
End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim i As Integer
GridEX4.MoveFirst
For i = 1 To GridEX4.RowCount
   up_Otros_Estudios
   GridEX4.MoveNext
Next
busca_otros

End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim i As Integer
GridEX5.MoveFirst
For i = 1 To GridEX5.RowCount
   up_Laboral
   GridEX5.MoveNext
Next
Estudios_Realizados

End Sub

Private Sub FunctButtX_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "BUSCAR"
         mostrar
End Select
End Sub

Private Sub FunctButt7_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Dim frMantFam As New Frm_MantenimientoFamiliar
        frMantFam.sCod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
        frMantFam.stip_Trabajador = GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)
        frMantFam.Txt_Codigo_Trabajador = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
        frMantFam.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        frMantFam.Frame5.Visible = False
        frMantFam.Show 1
        Set frMantFam = Nothing
    Case "MODIFICAR"
        
End Select
End Sub

Private Sub FunctButt8_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim Sec As String
Dim fnuevo As Boolean
Select Case ActionName
    Case "ADICIONAR"

        If GridEX1.RowCount = 0 Then Exit Sub
        Dim frMantOExt As New frmMantenimientoOtrosEstudios
        frMantOExt.sCod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
        frMantOExt.stip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
        frMantOExt.Txt_Codigo_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
        frMantOExt.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        frMantOExt.Caption = "Adicionar Otros Estudios"
        frMantOExt.sopcion = "1"
        frMantOExt.Show 1
        Set frMantOExt = Nothing
        busca_otros
    Case "MODIFICAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Dim frMantOExtM As New frmMantenimientoOtrosEstudios
        frMantOExtM.sCod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
        frMantOExtM.stip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
        frMantOExtM.txtCodTipoEstudio = GridEX4.Value(GridEX4.Columns("cod_Tipo").Index)
        frMantOExtM.txtDesTipoEstudio = GridEX4.Value(GridEX4.Columns("Tipo").Index)
        frMantOExtM.Txt_Codigo_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
        frMantOExtM.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        'frMantExpM.txtCodNivelEstudio = GridEX3.Value(GridEX3.Columns("Cod_Nivel").Index)
        'frMantExpM.txtDesNivelEstudio = GridEX3.Value(GridEX3.Columns("Nivel").Index)
        'frMantExpM.txtInstitucion = GridEX3.Value(GridEX3.Columns("Institucion").Index)
        frMantOExtM.Sec = GridEX4.Value(GridEX4.Columns("Sec").Index)
        frMantOExtM.Caption = "Modificar Otros Estudios"
        frMantOExtM.sopcion = "2"
        

        frMantOExtM.txtCurso = GridEX4.Value(GridEX4.Columns("Curso").Index)
        frMantOExtM.txtCentroEstudio = GridEX4.Value(GridEX4.Columns("Centro_Estudio").Index)
        If GridEX4.Value(GridEX4.Columns("cod_Tipo").Index) = "01" Then
            frMantOExtM.optBasico.Visible = True
            frMantOExtM.optIntermedio.Visible = True
            frMantOExtM.optAvanzado.Visible = True
            If GridEX4.Value(GridEX4.Columns("Nivel").Index) = "BASICO" Then
                frMantOExtM.optBasico.Value = True
            ElseIf GridEX4.Value(GridEX4.Columns("Nivel").Index) = "INTERMEDIO" Then
                frMantOExtM.optIntermedio.Value = True
            ElseIf GridEX4.Value(GridEX4.Columns("Nivel").Index) = "AVANZADO" Then
                frMantOExtM.optAvanzado.Value = True
            End If
        ElseIf GridEX4.Value(GridEX4.Columns("cod_Tipo").Index) = "02" Then
            frMantOExtM.lblNivel.Visible = True
            frMantOExtM.txtNivel.Visible = True
            frMantOExtM.txtNivel = GridEX4.Value(GridEX4.Columns("Nivel").Index)
        End If
        
        frMantOExtM.txtCodTipoEstudio.Enabled = False
        frMantOExtM.txtDesTipoEstudio.Enabled = False
        frMantOExtM.txtCodTipoEstudio.BackColor = &H8000000A
        frMantOExtM.txtDesTipoEstudio.BackColor = &H8000000A
        
        frMantOExtM.Show 1
        Set frMantOExtM = Nothing
        Sec = GridEX4.Value(GridEX4.Columns("clave").Index)
        busca_otros
        fnuevo = GridEX4.Find(GridEX4.Columns("clave").Index, jgexGreaterThanOrEqualTo, Sec)
         
        
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar este Estudio", vbYesNo + vbInformation, "IMPORTANTE") = vbYes Then
        strSQL = "EXEC Rh_Actualiza_Otros_Estudios '" & _
                    "3" & "','" & _
                    GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & _
                    Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & _
                    Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & _
                    GridEX4.Value(GridEX4.Columns("cod_Tipo").Index) & "','" & _
                    GridEX4.Value(GridEX4.Columns("Sec").Index) & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "'"
                    
            ExecuteSQL cCONNECT, strSQL
            MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
       End If
              
       busca_otros
    Case "SALIR"
       Unload Me
End Select
End Sub

Private Sub FunctButt9_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim Sec As String
Dim fnuevo As Boolean
Select Case ActionName
    Case "ADICIONAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Dim frMantExp As New frmMantenimientoExperienciaLaboral
        frMantExp.sCod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
        frMantExp.stip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
        frMantExp.Txt_Codigo_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
        frMantExp.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        frMantExp.Caption = "Adicionar Experiencia Laboral"
        frMantExp.sopcion = "1"
        frMantExp.Show 1
        Set frMantExp = Nothing
        busca_experiencia
    Case "MODIFICAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Dim frMantExpM As New frmMantenimientoExperienciaLaboral
        frMantExpM.sCod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
        frMantExpM.stip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
        frMantExpM.Txt_Codigo_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
        frMantExpM.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        'frMantExpM.txtCodNivelEstudio = GridEX3.Value(GridEX3.Columns("Cod_Nivel").Index)
        'frMantExpM.txtDesNivelEstudio = GridEX3.Value(GridEX3.Columns("Nivel").Index)
        'frMantExpM.txtInstitucion = GridEX3.Value(GridEX3.Columns("Institucion").Index)
        frMantExpM.Sec = GridEX5.Value(GridEX5.Columns("Sec").Index)
        frMantExp.Caption = "Modificar Experiencia Laboral"
        frMantExpM.sopcion = "2"
        If GridEX5.Value(GridEX5.Columns("Desde_Mes").Index) <> "" Then
          If GridEX5.Value(GridEX5.Columns("Desde").Index) = "    " Then
            frMantExpM.dtpFechaInicio = GridEX5.Value(GridEX5.Columns("Desde_Mes").Index) + "/" + GridEX5.Value(GridEX5.Columns("Hasta").Index)
          Else
            frMantExpM.dtpFechaInicio = GridEX5.Value(GridEX5.Columns("Desde_Mes").Index) + "/" + GridEX5.Value(GridEX5.Columns("Desde").Index)
          End If
        Else
            frMantExpM.dtpFechaInicio = ""
        End If
        If GridEX5.Value(GridEX5.Columns("Hasta_Mes").Index) <> "" Then
            frMantExpM.dtpFechaFin = GridEX5.Value(GridEX5.Columns("Hasta_Mes").Index) + "/" + GridEX5.Value(GridEX5.Columns("Hasta").Index)
        Else
            frMantExpM.dtpFechaFin = ""
        End If
        
        frMantExpM.txtEmpresa = GridEX5.Value(GridEX5.Columns("Empresa").Index)
        frMantExpM.txtCargo = GridEX5.Value(GridEX5.Columns("Cargo").Index)
        frMantExpM.txtJefeInmediato = GridEX5.Value(GridEX5.Columns("Jefe_Inmediato").Index)
        frMantExpM.txtMotivoCese = GridEX5.Value(GridEX5.Columns("Motivo_Cese").Index)
        
        frMantExpM.Show 1
        Set frMantExpM = Nothing
        Sec = GridEX5.Value(GridEX5.Columns("Sec").Index)
        busca_experiencia
        fnuevo = GridEX5.Find(GridEX5.Columns("Sec").Index, jgexGreaterThanOrEqualTo, Sec)
         
        
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar este Estudio", vbYesNo + vbInformation, "IMPORTANTE") = vbYes Then
        strSQL = "EXEC Rh_Actualiza_Experiencia_Laboral '" & _
                    "3" & "','" & _
                    GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & "','" & _
                    GridEX5.Value(GridEX5.Columns("Sec").Index) & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "','" & _
                    "" & "'"
                    
            ExecuteSQL cCONNECT, strSQL
            MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
       End If
              
       busca_experiencia
    Case "SALIR"
       Unload Me
End Select
End Sub


Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 0 Then
   'mostrar
End If
'If SSTab1.Tab = 1 Then
'    FAMILIA_BUSCA
If SSTab1.Tab = 1 Then
    Estudios_Realizados
ElseIf SSTab1.Tab = 3 Then
    busca_experiencia
ElseIf SSTab1.Tab = 2 Then
    busca_otros
ElseIf SSTab1.Tab = 4 Then
    busca_Documentacion_Adjunta
End If
'strSQL = "Rh_Muestra_Datos_Familiares  '" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & "'"
'Set GridEX2.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
'GridEX2.Columns("Cod_Fabrica").Width = 0
'GridEX2.Columns("Cod_Tipo").Width = 0
'GridEX2.Columns("Parentesco").Width = 800
    
'GridEX2.Columns("Codigo").Width = 800
'GridEX2.Columns("Codigo").Caption = "Codigo"
'GridEX2.Columns("Sec").Width = 400
'GridEX2.Columns("Apellido_Nombres").Width = 3000

End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
   
    oo.Workbooks.Open App.Path & "\Ficha_Personal.XLT"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index), GridEX1.Value(GridEX1.Columns("cod_trabajador").Index), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Sub Familia()
'Dim sql As String
'On Error GoTo hand
'
'
'    sql = "Rh_Actualiza_Datos_Familiares 'I','002','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
'      GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & "','" & GridEX2.Value(GridEX2.Columns("cod_Tipo").Index) & "','" & GridEX2.Value(GridEX2.Columns("Sec").Index) & "','" & GridEX2.Value(GridEX2.Columns("Apellido_Nombres").Index) & _
'        "','" & GridEX2.Value(GridEX2.Columns("Trabaja_Empresa").Index) & "','" & GridEX2.Value(GridEX2.Columns("Dependiente").Index) & "','" & GridEX2.Value(GridEX2.Columns("Fec_Nacimiento").Index) & "','" & GridEX2.Value(GridEX2.Columns("Grado_Instruccion").Index) & "'"
'
'        Call ExecuteSQL(cCONNECT, sql)
'        FAMILIA_BUSCA
'Exit Sub
'hand:
'    'SALVAR_CABECERA = False
'    ErrorHandler Err, "ASIGNAR_MAQUINA"
End Sub




Public Sub FAMILIA_BUSCA()

'If GridEX1.RowCount = 0 Then Exit Sub
'strSQL = "Rh_Muestra_Datos_Familiares  '" & Me.Txtcod_Fabrica & "','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & "'"
'Set GridEX2.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'
'GridEX2.Columns("Cod_Fabrica").Width = 0
'GridEX2.Columns("Cod_Tipo").Width = 0
'GridEX2.Columns("Parentesco").Width = 800
'
'GridEX2.Columns("Codigo").Width = 800
'GridEX2.Columns("Codigo").Caption = "Codigo"
'GridEX2.Columns("Sec").Width = 400
'GridEX2.Columns("Apellido_Nombres").Width = 3000

End Sub

Public Sub Estudios_Realizados()


If GridEX1.RowCount = 0 Then Exit Sub
strSQL = "Rh_Muestra_Estudios_Realizados  '" & Me.Txtcod_Fabrica & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "'"
Set GridEX3.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX3.SetFocus

GridEX3.Columns("Cod_Fabrica").Width = 0
GridEX3.Columns("Tip_Trabajador").Width = 0
GridEX3.Columns("Cod_Trabajador").Width = 0
GridEX3.Columns("Sec").Width = 0
GridEX3.Columns("Codigo").Width = 800
GridEX3.Columns("Nombres").Width = 3000
GridEX3.Columns("Fec_Ingreso").Width = 1000
GridEX3.Columns("Fec_Cese").Width = 900
GridEX3.Columns("FLg_Indicador_IE_Completa_Peru").Width = 0
GridEX3.Columns("Cod_Nivel").Width = 0
GridEX3.Columns("Des_Nivel").Width = 0
GridEX3.Columns("Cod_InsEdu").Width = 0
GridEX3.Columns("Des_Institucion").Width = 2500
GridEX3.Columns("Cod_Carrera").Width = 0
GridEX3.Columns("Des_Carrera").Width = 2400
GridEX3.Columns("Ano_Egreso").Width = 800
GridEX3.Columns("Fec_Registro").Width = 1100
GridEX3.Columns("Cod_Usuario").Width = 1100

GridEX3.Columns("Nombres").Caption = "Apellidos y Nombres"
GridEX3.Columns("Fec_Ingreso").Caption = "Fec.Ing."
GridEX3.Columns("Fec_Cese").Caption = "Fec.Cese"
GridEX3.Columns("Des_Institucion").Caption = "Institución"
GridEX3.Columns("Des_Carrera").Caption = "Carrera"
GridEX3.Columns("Ano_Egreso").Caption = "Año Egreso"
GridEX3.Columns("Fec_Registro").Caption = "Fec.Registro"
GridEX3.Columns("Cod_Usuario").Caption = "Usuario"


End Sub

Sub up_Estudios_Realizados()
Dim sql As String
On Error GoTo hand
    
 
    sql = "Rh_Actualiza_Estudios_Realizados 'I','002','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
      GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & "','" & GridEX3.Value(GridEX3.Columns("cod_Nivel").Index) & "','" & _
      GridEX3.Value(GridEX3.Columns("Sec").Index) & "','" & GridEX3.Value(GridEX3.Columns("Institucion").Index) & "','" & _
      GridEX3.Value(GridEX3.Columns("Desde_Mes").Index) & "','" & GridEX3.Value(GridEX3.Columns("Desde").Index) & _
      "','" & GridEX3.Value(GridEX3.Columns("Hasta_Mes").Index) & "','" & GridEX3.Value(GridEX3.Columns("Hasta").Index) & "','" & GridEX3.Value(GridEX3.Columns("Grado_Titulo").Index) & _
      "','" & GridEX3.Value(GridEX3.Columns("Lugar").Index) & "'"

      Call ExecuteSQL(cCONNECT, sql)

Exit Sub
hand:
    'SALVAR_CABECERA = False
    ErrorHandler err, "ASIGNAR_MAQUINA"
End Sub

Sub up_Otros_Estudios()
Dim sql As String
On Error GoTo hand
 
    sql = "Rh_Actualiza_Otros_Estudios 'I','002','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
      GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & "','" & GridEX4.Value(GridEX4.Columns("Sec").Index) & "','" & _
      GridEX4.Value(GridEX4.Columns("Cod_Tipo").Index) & "','" & GridEX4.Value(GridEX4.Columns("Curso").Index) & _
      "','" & GridEX4.Value(GridEX4.Columns("Centro_Estudio").Index) & "','" & GridEX4.Value(GridEX4.Columns("Nivel").Index) & "'"

 
      Call ExecuteSQL(cCONNECT, sql)

Exit Sub
hand:
    'SALVAR_CABECERA = False
    ErrorHandler err, "ASIGNAR_MAQUINA"
End Sub



Public Sub busca_experiencia()

If GridEX1.RowCount = 0 Then Exit Sub
strSQL = "Rh_Muestra_Experiencia_Laboral  '" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "'"
Set GridEX5.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


GridEX5.Columns("Cod_Fabrica").Width = 0
GridEX5.Columns("Codigo").Width = 800
GridEX5.Columns("Codigo").Caption = "Codigo"
GridEX5.Columns("Empresa").Width = 2500
GridEX5.Columns("Cargo").Width = 1500
GridEX5.Columns("Jefe_Inmediato").Width = 1500
GridEX5.Columns("Desde").Width = 800
GridEX5.Columns("Hasta").Width = 800
GridEX5.Columns("Desde_Mes").Width = 800
GridEX5.Columns("Hasta_Mes").Width = 800
GridEX5.Columns("Motivo_Cese").Width = 2000
GridEX5.Columns("Sec").Width = 400

End Sub


Sub up_Laboral()
Dim sql As String
On Error GoTo hand

   sql = "Rh_Actualiza_Experiencia_Laboral 'I','002','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & _
      GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & "','" & GridEX5.Value(GridEX5.Columns("Sec").Index) & "','" & GridEX5.Value(GridEX5.Columns("Empresa").Index) & _
      "','" & GridEX5.Value(GridEX5.Columns("cargo").Index) & "','" & GridEX5.Value(GridEX5.Columns("Jefe_Inmediato").Index) & "','" & GridEX5.Value(GridEX5.Columns("Desde_Mes").Index) & _
      "','" & GridEX5.Value(GridEX5.Columns("Desde").Index) & "','" & GridEX5.Value(GridEX5.Columns("Hasta_Mes").Index) & "','" & GridEX5.Value(GridEX5.Columns("Hasta").Index) & _
      "','" & GridEX5.Value(GridEX5.Columns("Motivo_Cese").Index) & "'"

      Call ExecuteSQL(cCONNECT, sql)

Exit Sub
hand:
    'SALVAR_CABECERA = False
    ErrorHandler err, "ASIGNAR_MAQUINA"
End Sub


Public Sub busca_otros()

If GridEX1.RowCount = 0 Then Exit Sub

strSQL = "Rh_Muestra_Otros_Estudios_Realizados  '" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "'"
Set GridEX4.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX4.Columns("Cod_Fabrica").Width = 0
GridEX4.Columns("Sec").Width = 400
GridEX4.Columns("Codigo").Width = 800
GridEX4.Columns("Codigo").Caption = "Codigo"
GridEX4.Columns("Cod_Tipo").Width = 0
GridEX4.Columns("Curso").Width = 2500
GridEX4.Columns("Centro_Estudio").Width = 2500
'GridEX4.Columns("clave").Width = 0

End Sub
Public Sub busca_Documentacion_Adjunta()
Dim Rs As New ADODB.Recordset
If GridEX1.RowCount = 0 Then Exit Sub

'strSQL = "exec rh_Muestra_Datos_Adicionales_Trabajador '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "'"
'    Set Rs = GetRecordset(cCONNECT, strSQL)
'    If Rs.RecordCount > 0 Then
'        If Rs!Flg_Cert_Conducta_Pnp = "S" Then Me.Check1.Value = 1
'        If Rs!Flg_Cert_Domiciliario = "S" Then Me.Check2.Value = 1
'        If Rs!Flg_Cert_Antecedentes_Penales = "S" Then Me.Check3.Value = 1
'        If Rs!Flg_Cert_Antecedentes_Judiciales = "S" Then Me.Check4.Value = 1
'        If Rs!Flg_Cert_Salud = "S" Then Me.Check5.Value = 1
'        If Rs!Flg_Fotocopia_Dni = "S" Then Me.Check6.Value = 1
'        If Rs!Flg_Fotocopia_Libreta_Militar = "S" Then Me.Check7.Value = 1
'        If Rs!Flg_Fotocopia_Brevete = "S" Then Me.Check8.Value = 1
'        If Rs!Flg_Part_Nac_HijosO = "S" Then Me.Check9.Value = 1
'        If Rs!Flg_Certificados_Trabajo = "S" Then Me.Check10.Value = 1
'        If Rs!Flg_Examen_Medico = "S" Then Me.Check11.Value = 1
'        If Rs!Flg_Evaluacion_Psicologica = "S" Then Me.Check12.Value = 1
'
'
'    End If
'Set Rs = Nothing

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
    End If

End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" And sopcion = "1" Then
         Txt_Tipo.SetFocus
    ElseIf Me.Txtcod_Fabrica <> "" And sopcion = "2" Then
        Me.TxtTip_Trabajador.SetFocus
    ElseIf Me.Txtcod_Fabrica <> "" And sopcion = "3" Then
        Me.Txt_Centro.SetFocus
    End If
End If

End Sub
Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    Me.FunctButtX.SetFocus
End If

End Sub
Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        FunctButt1.SetFocus
    End If
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
 
   ' TxtTip_Trabajador = UCase(TxtTip_Trabajador)
    'TxtCod_Trabajador.SetFocus
    
    
    If KeyAscii = 13 Then
        If Trim(Me.TxtTip_Trabajador.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR3(2)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR3(1)
        End If
    'TxtCod_Trabajador.SetFocus
End If
    
End Sub
Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "' and tip_trabajador like '%" & TxtTip_Trabajador.Text & "%'"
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
Set Rs = Nothing
End Sub
Public Sub BUSCA_TIPTRABAJADOR3(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Tip_Planilla as 'Código' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.TxtTip_Trabajador.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    If Trim(DevuelveCampo(strSQL, cCONNECT)) <> "" Then
                        Me.TxtTip_Trabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                        Me.TxtCod_Trabajador.SetFocus
                    End If
                    
        Case 2:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.TxtTip_Trabajador = UCase(Trim(Codigo))
                        Me.TxtCod_Trabajador.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                     
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    If Me.Txt_Planilla.Text <> "" Then Me.FunctButtX.SetFocus
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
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
                        Me.FunctButtX.SetFocus
                    Else
                        Me.Txt_Tipo = ""
                        Me.Txt_Planilla = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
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
            Txtcod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
            'Me.Txt_Tipo.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub Option1_Click()
sopcion = "1"
TxtTip_Trabajador = ""
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
Txtcod_Fabrica.SetFocus
End Sub

Private Sub Option2_Click()
sopcion = "2"
TxtTip_Trabajador.SetFocus
End Sub

Private Sub Option3_Click()
sopcion = "3"
Txtcod_Fabrica.SetFocus
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    If Txt_Centro.Text = "" Then
        BuscaCosto 2
    End If
    FunctButtX.SetFocus
End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
    FunctButt1.SetFocus
End If
End Sub

Sub Salvar_DatosF()
    On Error GoTo Salvar_DatosErr
    Dim sCod_FabricaA As String
    
 
    Screen.MousePointer = vbHourglass
''''''''''''''''''''

        strSQL = "EXEC rh_Actualiza_Datos_Adicionales_Trabajador '" & _
        "2" & "','" & _
        GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & _
        "" & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "'," & "null" & ",'" & "" & "','" & _
        "" & "','" & "" & "','" & "" & "','" & "" & "','" & _
        IIf((Check1.Value = 0), "N", "S") & "','" & IIf((Check2.Value = 0), "N", "S") & "','" & _
        IIf((Check3.Value = 0), "N", "S") & "','" & IIf((Check4.Value = 0), "N", "S") & "','" & _
        IIf((Check5.Value = 0), "N", "S") & "','" & IIf((Check6.Value = 0), "N", "S") & "','" & _
        IIf((Check7.Value = 0), "N", "S") & "','" & IIf((Check8.Value = 0), "N", "S") & "','" & _
        IIf((Check9.Value = 0), "N", "S") & "','" & IIf((Check10.Value = 0), "N", "S") & "','" & _
        IIf((Check11.Value = 0), "N", "S") & "','" & _
        IIf((Check12.Value = 0), "N", "S") & "','" & _
        "" & "','" & _
        "" & "','" & _
        "" & "','" & _
        "" & "','" & _
        "" & "','" & _
        "" & "','" & _
        "" & "'"
        
        
        ExecuteCommandSQL cCONNECT, strSQL

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub


Public Sub BuscaCosto(Opcion As String)
Dim rstAux As ADODB.Recordset
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    'strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "'"
      strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Txtcod_Fabrica & "'"

    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 1000
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Centro = Trim(rstAux!cod_Cencost)
            Txt_Centro.Tag = Trim(rstAux!cod_Cencost)
            Txt_Descosto = Trim(rstAux!Descripcion)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Centro De costo (" & Opcion & ")"
End Sub



Sub ReporteF()

Dim Rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion



    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Ficha_Personal.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index), Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1), Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4), cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
