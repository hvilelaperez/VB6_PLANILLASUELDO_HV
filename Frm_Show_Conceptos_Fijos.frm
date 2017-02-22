VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_Show_Conceptos_Fijos 
   Caption         =   "Mantenimiento De Trabajadores"
   ClientHeight    =   9360
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   14055
   LinkTopic       =   "Form1"
   ScaleHeight     =   9360
   ScaleWidth      =   14055
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt5 
      Height          =   645
      Left            =   510
      TabIndex        =   68
      Top             =   8625
      Width           =   13050
      _ExtentX        =   23019
      _ExtentY        =   1138
      Custom          =   $"Frm_Show_Conceptos_Fijos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   620
      ControlSeparator=   30
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   540
      Left            =   60
      TabIndex        =   10
      Top             =   8040
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   953
      Custom          =   $"Frm_Show_Conceptos_Fijos.frx":0432
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1130
      ControlHeigth   =   520
      ControlSeparator=   30
   End
   Begin VB.Frame Frame2 
      Height          =   5895
      Left            =   0
      TabIndex        =   7
      Top             =   2100
      Width           =   14055
      Begin VB.Frame fraModificaNombres 
         Caption         =   "Modificar Nombres de Trabajador"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4245
         Left            =   3684
         TabIndex        =   30
         Top             =   720
         Width           =   7215
         Begin VB.Frame Frame5 
            Height          =   3225
            Left            =   120
            TabIndex        =   31
            Top             =   240
            Width           =   6975
            Begin VB.TextBox txtDes_MotivoCese 
               Enabled         =   0   'False
               Height          =   285
               Left            =   2880
               TabIndex        =   73
               Top             =   1320
               Width           =   3855
            End
            Begin VB.TextBox txtCod_MotivoCese 
               Enabled         =   0   'False
               Height          =   285
               Left            =   2040
               TabIndex        =   72
               Top             =   1320
               Width           =   735
            End
            Begin VB.TextBox txtReloj 
               Height          =   315
               Left            =   2040
               TabIndex        =   70
               Top             =   2760
               Width           =   4695
            End
            Begin VB.TextBox txt_ApTrabajador 
               Height          =   285
               Left            =   2040
               TabIndex        =   32
               Top             =   1665
               Width           =   4695
            End
            Begin VB.TextBox txt_AmTrabajador 
               Height          =   285
               Left            =   2040
               TabIndex        =   34
               Top             =   2025
               Width           =   4695
            End
            Begin VB.TextBox txt_NoTrabajador 
               Height          =   285
               Left            =   2040
               TabIndex        =   36
               Top             =   2385
               Width           =   4695
            End
            Begin MSComCtl2.DTPicker dtpFecIngreso 
               Height          =   300
               Left            =   2040
               TabIndex        =   41
               Top             =   240
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   529
               _Version        =   393216
               Format          =   123469825
               CurrentDate     =   38785
            End
            Begin MSComCtl2.DTPicker dtpFecCese 
               Height          =   300
               Left            =   2040
               TabIndex        =   42
               Top             =   960
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   529
               _Version        =   393216
               CheckBox        =   -1  'True
               Format          =   123469825
               CurrentDate     =   38785
            End
            Begin MSComCtl2.DTPicker Dtcontrato 
               Height          =   300
               Left            =   2040
               TabIndex        =   67
               Top             =   600
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   529
               _Version        =   393216
               CheckBox        =   -1  'True
               Format          =   123469825
               CurrentDate     =   38785
            End
            Begin VB.Image ImgEPS 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   915
               Left            =   4155
               Picture         =   "Frm_Show_Conceptos_Fijos.frx":08B5
               Stretch         =   -1  'True
               Top             =   285
               Visible         =   0   'False
               Width           =   2565
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Motivo Cese :"
               Height          =   195
               Left            =   480
               TabIndex        =   74
               Top             =   1320
               Width           =   975
            End
            Begin VB.Label Label8 
               Caption         =   "Reloj:"
               Height          =   255
               Left            =   480
               TabIndex        =   69
               Top             =   2880
               Width           =   735
            End
            Begin VB.Label Label7 
               Caption         =   "Fecha Ult Contrato"
               Height          =   255
               Left            =   480
               TabIndex        =   66
               Top             =   600
               Width           =   1335
            End
            Begin VB.Label F 
               Caption         =   "Fec Ingreso"
               Height          =   255
               Left            =   480
               TabIndex        =   44
               Top             =   240
               Width           =   855
            End
            Begin VB.Label Label52 
               Caption         =   "Fec Cese"
               Height          =   255
               Left            =   480
               TabIndex        =   43
               Top             =   960
               Width           =   735
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Apellido Paterno :"
               Height          =   195
               Left            =   480
               TabIndex        =   38
               Top             =   1680
               Width           =   1275
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "Apellido Materno :"
               Height          =   195
               Left            =   480
               TabIndex        =   35
               Top             =   2085
               Width           =   1290
            End
            Begin VB.Label Label48 
               AutoSize        =   -1  'True
               Caption         =   "Nombres :"
               Height          =   195
               Left            =   480
               TabIndex        =   33
               Top             =   2445
               Width           =   750
            End
         End
         Begin FunctionsButtons.FunctButt FunctButt4 
            Height          =   510
            Left            =   2535
            TabIndex        =   37
            Top             =   3600
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Show_Conceptos_Fijos.frx":6CDC
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin VB.Frame frmImprime 
         Caption         =   "Impresión"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Left            =   4800
         TabIndex        =   25
         Top             =   3000
         Width           =   3975
         Begin VB.Frame Frame4 
            Height          =   975
            Left            =   360
            TabIndex        =   27
            Top             =   240
            Width           =   3375
            Begin VB.OptionButton optTrabajadores 
               Caption         =   "Trabajadores"
               Height          =   255
               Left            =   360
               TabIndex        =   29
               Top             =   240
               Width           =   2775
            End
            Begin VB.OptionButton optDerechoHabientes 
               Caption         =   "Derecho Habientes"
               Height          =   255
               Left            =   360
               TabIndex        =   28
               Top             =   600
               Width           =   2535
            End
         End
         Begin FunctionsButtons.FunctButt FunctButt3 
            Height          =   510
            Left            =   720
            TabIndex        =   26
            Top             =   1320
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Show_Conceptos_Fijos.frx":6D72
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   5685
         Left            =   60
         TabIndex        =   9
         Top             =   150
         Width           =   13935
         _ExtentX        =   24580
         _ExtentY        =   10028
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Show_Conceptos_Fijos.frx":6E08
         Column(2)       =   "Frm_Show_Conceptos_Fijos.frx":6ED0
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Show_Conceptos_Fijos.frx":6F74
         FormatStyle(2)  =   "Frm_Show_Conceptos_Fijos.frx":70AC
         FormatStyle(3)  =   "Frm_Show_Conceptos_Fijos.frx":715C
         FormatStyle(4)  =   "Frm_Show_Conceptos_Fijos.frx":7210
         FormatStyle(5)  =   "Frm_Show_Conceptos_Fijos.frx":72E8
         FormatStyle(6)  =   "Frm_Show_Conceptos_Fijos.frx":73A0
         ImageCount      =   0
         PrinterProperties=   "Frm_Show_Conceptos_Fijos.frx":7480
      End
      Begin VB.Frame fraCambiosPropuestos 
         Caption         =   "Cambios Propuestos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   3690
         TabIndex        =   54
         Top             =   1530
         Visible         =   0   'False
         Width           =   6585
         Begin FunctionsButtons.FunctButt fnbCambioPropuesto 
            Height          =   510
            Left            =   2370
            TabIndex        =   64
            Top             =   1410
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Show_Conceptos_Fijos.frx":7658
            Orientacion     =   0
            Style           =   1
            Language        =   1
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.TextBox Txt_Codcargo 
            Height          =   285
            Left            =   1350
            TabIndex        =   62
            Top             =   630
            Width           =   645
         End
         Begin VB.TextBox Txt_Cargo 
            Height          =   285
            Left            =   1980
            TabIndex        =   61
            Top             =   630
            Width           =   4455
         End
         Begin VB.TextBox Txt_Descosto2 
            Height          =   285
            Left            =   1980
            TabIndex        =   59
            Top             =   300
            Width           =   4455
         End
         Begin VB.TextBox Txt_Centro2 
            Height          =   285
            Left            =   1350
            TabIndex        =   58
            Top             =   300
            Width           =   645
         End
         Begin VB.TextBox txtEstablecimiento 
            Height          =   285
            Left            =   1980
            TabIndex        =   56
            Top             =   930
            Width           =   4455
         End
         Begin VB.TextBox txtCodEstablecimiento 
            Height          =   285
            Left            =   1350
            TabIndex        =   55
            Top             =   930
            Width           =   645
         End
         Begin VB.Label Label6 
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Height          =   45
            Left            =   0
            TabIndex        =   65
            Top             =   1290
            Width           =   6585
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Cargo"
            Height          =   195
            Left            =   180
            TabIndex        =   63
            Top             =   675
            Width           =   420
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Centro Costo"
            Height          =   195
            Left            =   180
            TabIndex        =   60
            Top             =   345
            Width           =   915
         End
         Begin VB.Label Label62 
            AutoSize        =   -1  'True
            Caption         =   "Establecimiento"
            Height          =   195
            Left            =   180
            TabIndex        =   57
            Top             =   960
            Width           =   1110
         End
      End
      Begin VB.Frame fraReingreso 
         Caption         =   "Mensajes de Validacion de Reingreso"
         Height          =   4185
         Left            =   3270
         TabIndex        =   45
         Top             =   510
         Visible         =   0   'False
         Width           =   7185
         Begin VB.CommandButton cmdCerrar 
            Caption         =   "&Cerrar"
            Height          =   405
            Left            =   6180
            TabIndex        =   47
            Top             =   3690
            Width           =   885
         End
         Begin VB.ListBox lstMensajes 
            Height          =   3375
            Left            =   210
            TabIndex        =   46
            Top             =   270
            Width           =   6885
         End
         Begin VB.Label lblMensaje 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   315
            Left            =   240
            TabIndex        =   48
            Top             =   3720
            Width           =   5715
         End
      End
      Begin VB.Frame fraRecibioCharlaWrap 
         Caption         =   "Recibio Charla Wrap"
         Height          =   1515
         Left            =   4110
         TabIndex        =   51
         Top             =   2010
         Visible         =   0   'False
         Width           =   2895
         Begin VB.CheckBox chkRecibioCharlaWrap 
            Caption         =   "Recibio Charla Wrap"
            Height          =   315
            Left            =   300
            TabIndex        =   52
            Top             =   270
            Width           =   2205
         End
         Begin FunctionsButtons.FunctButt FunctButt6 
            Height          =   510
            Left            =   180
            TabIndex        =   53
            Top             =   720
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Show_Conceptos_Fijos.frx":76EF
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2085
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14055
      Begin VB.Frame frmFechas 
         Height          =   525
         Left            =   9720
         TabIndex        =   75
         Top             =   120
         Visible         =   0   'False
         Width           =   4155
         Begin MSComCtl2.DTPicker dtpFechaIni 
            Height          =   300
            Left            =   720
            TabIndex        =   78
            Top             =   150
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   123469825
            CurrentDate     =   38785
         End
         Begin MSComCtl2.DTPicker dtpFechaFin 
            Height          =   300
            Left            =   2730
            TabIndex        =   79
            Top             =   150
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   123469825
            CurrentDate     =   38785
         End
         Begin VB.Label Label13 
            Caption         =   "Hasta:"
            Height          =   255
            Left            =   2190
            TabIndex        =   77
            Top             =   210
            Width           =   525
         End
         Begin VB.Label Label12 
            Caption         =   "Desde:"
            Height          =   255
            Left            =   120
            TabIndex        =   76
            Top             =   210
            Width           =   525
         End
      End
      Begin VB.CheckBox chkporcesar 
         Caption         =   "Solo por cesar"
         Height          =   255
         Left            =   8640
         TabIndex        =   71
         Top             =   990
         Width           =   2775
      End
      Begin VB.OptionButton Option5 
         Caption         =   "Nombre del Trabajador"
         Height          =   255
         Left            =   150
         TabIndex        =   50
         Top             =   1710
         Width           =   2415
      End
      Begin VB.TextBox txtgeneral 
         Height          =   285
         Left            =   3240
         TabIndex        =   49
         Top             =   1680
         Width           =   4485
      End
      Begin VB.TextBox txtDNI 
         Height          =   285
         Left            =   8640
         MaxLength       =   10
         TabIndex        =   40
         Top             =   1350
         Width           =   1845
      End
      Begin VB.OptionButton Option4 
         Caption         =   "DNI"
         Height          =   255
         Left            =   7920
         TabIndex        =   39
         Top             =   1380
         Width           =   1455
      End
      Begin VB.CheckBox chkFiltrarRTPS 
         Caption         =   "Pendientes para Actualización RTPS"
         Height          =   195
         Left            =   8640
         TabIndex        =   24
         Top             =   720
         Width           =   3030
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
         Left            =   12480
         TabIndex        =   22
         Top             =   990
         Width           =   675
      End
      Begin VB.CheckBox Chk_Cesados 
         Caption         =   "Cesados"
         Height          =   255
         Left            =   8640
         TabIndex        =   21
         Top             =   300
         Width           =   975
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Centro Costo"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   1200
         Width           =   1455
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Planilla"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   3240
         MaxLength       =   1
         TabIndex        =   16
         Top             =   975
         Width           =   420
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   3675
         MaxLength       =   4
         TabIndex        =   15
         Top             =   975
         Width           =   780
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   4515
         TabIndex        =   14
         Top             =   975
         Width           =   3105
      End
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   3240
         MaxLength       =   5
         TabIndex        =   13
         Top             =   1350
         Width           =   975
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   4200
         TabIndex        =   12
         Top             =   1350
         Width           =   3495
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   615
         Left            =   12240
         TabIndex        =   8
         Top             =   1410
         Width           =   1365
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
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3240
         MaxLength       =   3
         TabIndex        =   1
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   3960
         TabIndex        =   2
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   3960
         TabIndex        =   4
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   3240
         TabIndex        =   3
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nº Trabajadores"
         Height          =   195
         Left            =   12240
         TabIndex        =   23
         Top             =   720
         Width           =   1155
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   1920
         TabIndex        =   17
         Top             =   960
         Width           =   810
      End
      Begin VB.Label Label2 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   1920
         TabIndex        =   11
         Top             =   1350
         Width           =   1215
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   1920
         TabIndex        =   6
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   1920
         TabIndex        =   5
         Top             =   600
         Width           =   1125
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   8640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Show_Conceptos_Fijos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo      As String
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
Dim sCodigo_Area As String
Dim strSQLReporte As String
Private Function verifica_convenio_vigente() As String

Dim Rs As New ADODB.Recordset
Dim misql As String
Dim validacion As String
Dim moneda As String

validacion = ""
Set Rs = New ADODB.Recordset

misql = "SELECT c.inversion_empresa,COALESCE(c.moneda_inversion_empresa,'') AS moneda_inversion_empresa ," _
        & "COALESCE(c.convenio_fecha_inicio,'01-01-1900') AS convenio_fecha_inicio," _
        & "COALESCE(c.convenio_fecha_final,'01-01-1900') AS convenio_fecha_final" _
        & " FROM RH_CAPACITACION_TRABAJADOR c" _
        & " INNER JOIN TG_OPERARIO t ON c.Cod_Trabajador = t.Cod_Trabajador and c.Tip_Trabajador = t.Tip_Trabajador" _
        & " where C.estado = 0" _
        & " And t.Tip_Trabajador = '" & UCase(Trim(TxtTip_Trabajador.Text)) & "'" _
        & " And t.Cod_Trabajador = '" & Trim(Me.TxtCod_Trabajador.Text) & "'"
Rs.CursorLocation = adUseClient
Rs.Open misql, cCONNECT, adOpenDynamic, adLockOptimistic
If Rs.RecordCount > 0 Then
     Rs.MoveFirst
     While Rs.EOF = False
        If IsNull(Me.dtpFecCese.Value) = False Then
            If CDate(Me.dtpFecCese.Value) < CDate(Rs("convenio_fecha_final").Value) Then
                If UCase(Trim(Rs("moneda_inversion_empresa").Value)) = "SOLES" Then
                    moneda = "S/."
                End If
                If UCase(Trim(Rs("moneda_inversion_empresa").Value)) = "DOLARES" Then
                    moneda = "U$/."
                End If
'                validacion = "El trabajador seleccionado tiene CONVENIO VIGENTE con FECHA : " & Format(RS("convenio_fecha_final").Value, "DD-MM-YYYY") _
                        & " por un importe de : " & moneda & " " & Format(RS("inversion_empresa"), "#,###,###0.00")
                validacion = validacion & Chr(13) & "FECHA : " & Format(Rs("convenio_fecha_final").Value, "DD-MM-YYYY") _
                        & " por un importe de : " & moneda & " " & Format(Rs("inversion_empresa"), "#,###,###0.00") & Chr(13)
            End If
        End If
        Rs.MoveNext
     Wend
End If

verifica_convenio_vigente = validacion
Set Rs = Nothing


End Function

Private Sub Chk_Cesados_Click()
    If Chk_Cesados.Value = 1 Then frmFechas.Visible = True Else frmFechas.Visible = False
End Sub

Private Sub CmdCerrar_Click()
    fraReingreso.Visible = False
End Sub


Private Sub dtpFecCese_Click()

If (IIf(IsNull(Me.dtpFecCese.Value), "NULL", "'" & Me.dtpFecCese.Value & "'")) <> "NULL" Then
      txtCod_MotivoCese.Enabled = True
      txtDes_MotivoCese.Enabled = True
   Else
      txtCod_MotivoCese.Enabled = False
      txtDes_MotivoCese.Enabled = False
End If

End Sub

Private Sub fnbCambioPropuesto_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            If CambiosPropuestos Then
                fraCambiosPropuestos.Visible = False
                GridEX1.Enabled = True
                Frame1.Enabled = True
                Call mostrar
            End If
        Case "CANCELAR"
            fraCambiosPropuestos.Visible = False
            GridEX1.Enabled = True
            Frame1.Enabled = True
    End Select
End Sub

Private Sub Form_Load()
Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt2.FunctionsUser = sSeguridad
    FunctButt5.FunctionsUser = sSeguridad
    sOpcion = "1"
    frmImprime.Visible = False
    fraModificaNombres.Visible = False
    dtpFechaIni.Value = "01/01/2000"
    dtpFechaFin.Value = Date
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            mostrar
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "CONFIJOS"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Detalle_Conceptos.STIPO = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
    Frm_Detalle_Conceptos.Stip_planilla = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
    Frm_Detalle_Conceptos.Stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
    Frm_Detalle_Conceptos.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
    Frm_Detalle_Conceptos.Scod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
    Frm_Detalle_Conceptos.Caption = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) & " " & GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) & " " & GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index)
    Frm_Detalle_Conceptos.mostrar
    Frm_Detalle_Conceptos.Show 1

Case "FAMILIARES"
   If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Show_Detalle_Familiar.Scod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
    Frm_Show_Detalle_Familiar.Stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
    Frm_Show_Detalle_Familiar.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
    Frm_Show_Detalle_Familiar.Caption = "Datos Familiares :" & GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) & " " & GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) & " " & GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index)
    
    Frm_Show_Detalle_Familiar.Sdestrabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) & " " & GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) & " " & GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index)
   
    Frm_Show_Detalle_Familiar.Scod_via = GridEX1.Value(GridEX1.Columns("cod_via").Index)
    Frm_Show_Detalle_Familiar.Sdes_via = GridEX1.Value(GridEX1.Columns("des_via").Index)
    Frm_Show_Detalle_Familiar.Snombre_domicilio = GridEX1.Value(GridEX1.Columns("nombre_domicilio").Index)
    Frm_Show_Detalle_Familiar.Snumero_domicilio = GridEX1.Value(GridEX1.Columns("numero_domicilio").Index)
    Frm_Show_Detalle_Familiar.Sinterior_domicilio = GridEX1.Value(GridEX1.Columns("interior_domicilio").Index)
    Frm_Show_Detalle_Familiar.Scod_zona = GridEX1.Value(GridEX1.Columns("cod_zona").Index)
    Frm_Show_Detalle_Familiar.Sdes_zona = GridEX1.Value(GridEX1.Columns("des_zona").Index)
    Frm_Show_Detalle_Familiar.Snom_zona_domicilio = GridEX1.Value(GridEX1.Columns("nom_zona_domicilio").Index)
    Frm_Show_Detalle_Familiar.Sreferencia_domicilio = GridEX1.Value(GridEX1.Columns("referencia_domicilio").Index)
    Frm_Show_Detalle_Familiar.Sdes_zona = GridEX1.Value(GridEX1.Columns("des_zona").Index)
    Frm_Show_Detalle_Familiar.Snom_zona_domicilio = GridEX1.Value(GridEX1.Columns("nom_zona_domicilio").Index)
    
    Frm_Show_Detalle_Familiar.Scod_ubigeo1 = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Ubigeo").Index))
    Frm_Show_Detalle_Familiar.Sdes_ubigeo1 = DevuelveCampo("Select Dbo.TG_Encuentra_Descripcion_Ubigeo('" & RTrim(GridEX1.Value(GridEX1.Columns("Cod_Ubigeo").Index)) & "')", cCONNECT)

    Frm_Show_Detalle_Familiar.TipDocumento = GridEX1.Value(GridEX1.Columns("Cod_TipoDocIde").Index)
    Frm_Show_Detalle_Familiar.NroDocumento = GridEX1.Value(GridEX1.Columns("Nro_DocIde").Index)

    Frm_Show_Detalle_Familiar.FAMILIARES
    Frm_Show_Detalle_Familiar.Show 1
   
Case "TRABAJADOR"
    If GridEX1.RowCount = 0 Then Exit Sub

    Frm_ManteTrabajadores.Stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
    'Frm_ManteTrabajadores.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
   
    Frm_ManteTrabajadores.Txt_Codigo_Trabajador = GridEX1.Value(GridEX1.Columns("Codigo").Index)
    Frm_ManteTrabajadores.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) & " " & GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) & " " & GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index)
    Frm_ManteTrabajadores.Caption = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) & " " & GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) & " " & GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index)
    
    If GridEX1.Value(GridEX1.Columns("Fec_Nacimiento").Index) <> "NULL" Then
        Frm_ManteTrabajadores.DTPicker1 = GridEX1.Value(GridEX1.Columns("Fec_Nacimiento").Index)
    End If
    
    Frm_ManteTrabajadores.Txt_CodBanco = GridEX1.Value(GridEX1.Columns("Cod_Banco_Deposito").Index)
    Frm_ManteTrabajadores.Txt_Banco = GridEX1.Value(GridEX1.Columns("Banco_Deposito").Index)
    Frm_ManteTrabajadores.Txt_Cuspp = GridEX1.Value(GridEX1.Columns("Cod_Cuspp").Index)
    Frm_ManteTrabajadores.DTPFechaAfp = GridEX1.Value(GridEX1.Columns("fec_Afiliacion_AFP").Index)
    
    Frm_ManteTrabajadores.Txt_Cuenta = GridEX1.Value(GridEX1.Columns("Cod_Cuenta_Deposito").Index)
    Frm_ManteTrabajadores.Txt_Tipo = GridEX1.Value(GridEX1.Columns("Cod_TipoDocIde").Index)
    Frm_ManteTrabajadores.Txt_Documento = GridEX1.Value(GridEX1.Columns("Tipo_Documento").Index)
    Frm_ManteTrabajadores.Txt_Numero = GridEX1.Value(GridEX1.Columns("Nro_DocIde").Index)
    Frm_ManteTrabajadores.Txt_Centro = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Cencost").Index))
    Frm_ManteTrabajadores.Txt_Descosto = RTrim(GridEX1.Value(GridEX1.Columns("Costo").Index))
    Frm_ManteTrabajadores.Scod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
    Frm_ManteTrabajadores.Txt_Codigo = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Afp").Index))
    Frm_ManteTrabajadores.txtDescripcion = RTrim(GridEX1.Value(GridEX1.Columns("Afp").Index))
    Frm_ManteTrabajadores.Txt_Autogenerado = RTrim(GridEX1.Value(GridEX1.Columns("autogenerado").Index))
    
    Frm_ManteTrabajadores.Txt_Adelanto_Quincena = GridEX1.Value(GridEX1.Columns("Sueldo_Opcional").Index)
    
    Frm_ManteTrabajadores.Txt_Cargo = RTrim(GridEX1.Value(GridEX1.Columns("Cargo").Index))
    Frm_ManteTrabajadores.Txt_Codcargo = RTrim(GridEX1.Value(GridEX1.Columns("cod_Ocupacion").Index))
    
    Frm_ManteTrabajadores.SAfp = RTrim(GridEX1.Value(GridEX1.Columns("flg_Afp").Index))
    Frm_ManteTrabajadores.SSnp = RTrim(GridEX1.Value(GridEX1.Columns("flg_snp").Index))
    Frm_ManteTrabajadores.sjub = RTrim(GridEX1.Value(GridEX1.Columns("flg_jubilado").Index))
    Frm_ManteTrabajadores.SAfiliar = RTrim(GridEX1.Value(GridEX1.Columns("Flg_PorAfiliar").Index))
    
    'Frm_ManteTrabajadores.chkporcesar = RTrim(GridEX1.Value(GridEX1.Columns("Por_cesar").Index))
    Frm_ManteTrabajadores.vCarga = True
    If RTrim(GridEX1.Value(GridEX1.Columns("Por_cesar").Index)) = "N" Then
        Frm_ManteTrabajadores.chkporcesar.Value = 0
        Frm_ManteTrabajadores.dtpFecPorCesar.Value = Date
    Else
        Frm_ManteTrabajadores.chkporcesar.Value = 1
        
        If Not IsNull(GridEX1.Value(GridEX1.Columns("Fec_Por_Cesar").Index)) Then
            Frm_ManteTrabajadores.dtpFecPorCesar.Value = RTrim(GridEX1.Value(GridEX1.Columns("Fec_Por_Cesar").Index))
        End If
    End If
    Frm_ManteTrabajadores.vCarga = False
    
    If Frm_ManteTrabajadores.SSnp = "S" Then
        Frm_ManteTrabajadores.Fra_Cuspp.Visible = False
        Frm_ManteTrabajadores.Opt_Afp.Value = False
        Frm_ManteTrabajadores.Opt_Snp.Value = True
        Frm_ManteTrabajadores.optAfiliar.Value = False
    End If
    
    If Frm_ManteTrabajadores.SAfp = "S" Then
        Frm_ManteTrabajadores.Fra_Cuspp.Visible = True
        Frm_ManteTrabajadores.Opt_Afp.Value = True
        Frm_ManteTrabajadores.Opt_Snp.Value = False
        Frm_ManteTrabajadores.optAfiliar.Value = False
    End If
    
    If Frm_ManteTrabajadores.sjub = "S" Then
        Frm_ManteTrabajadores.Fra_Cuspp.Visible = False
        Frm_ManteTrabajadores.DTPFechaAfp.Visible = False
        Frm_ManteTrabajadores.Opt_Afp.Value = False
        Frm_ManteTrabajadores.Opt_Snp.Value = False
        Frm_ManteTrabajadores.optjub.Value = True
        Frm_ManteTrabajadores.optAfiliar.Value = False
    End If
    
    If Frm_ManteTrabajadores.SAfiliar = "S" Then
        Frm_ManteTrabajadores.Fra_Cuspp.Visible = False
        Frm_ManteTrabajadores.Opt_Afp.Value = False
        Frm_ManteTrabajadores.Opt_Snp.Value = False
        Frm_ManteTrabajadores.optAfiliar.Value = True
    End If
    
    Frm_ManteTrabajadores.Txt_CodBanco_cts = GridEX1.Value(GridEX1.Columns("Cod_Banco_Deposito_cts").Index)
    Frm_ManteTrabajadores.Txt_Banco_cts = GridEX1.Value(GridEX1.Columns("Banco_cts").Index)
    Frm_ManteTrabajadores.Txt_Cuenta_cts = GridEX1.Value(GridEX1.Columns("Cod_Cuenta_Cts").Index)
    BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Moneda").Index), 1, Frm_ManteTrabajadores.Cbo_Moneda
    BuscaCombo GridEX1.Value(GridEX1.Columns("Codigo_categoria").Index), 1, Frm_ManteTrabajadores.Cbo_Categoria
    BuscaCombo GridEX1.Value(GridEX1.Columns("CodTipoTraba").Index), 1, Frm_ManteTrabajadores.Cbo_Condicion
         
    If CDbl(RTrim(GridEX1.Value(GridEX1.Columns("flg_familia").Index))) > 0 Then
            Frm_ManteTrabajadores.Chk_Familia.Value = 1
    Else
            Frm_ManteTrabajadores.Chk_Familia.Value = 0
    End If
    
    If GridEX1.Value(GridEX1.Columns("Flg_Scrt").Index) = "S" Then
            Frm_ManteTrabajadores.optSiSctrSalud = True
            Frm_ManteTrabajadores.frmSctrSalud.Visible = True
            'Frm_ManteTrabajadores.CHK_SCRT.Value = 1
    Else
            Frm_ManteTrabajadores.optNoSctrSalud = True
    End If
    
    Frm_ManteTrabajadores.fabrica = Txtcod_Fabrica.Text
    Frm_ManteTrabajadores.fabrica_desc = TxtNom_Fabrica.Text
    
    If GridEX1.Value(GridEX1.Columns("sexo").Index) = "M" Then
        Frm_ManteTrabajadores.optMasculino = True
        Frm_ManteTrabajadores.optFemenino = False
    ElseIf GridEX1.Value(GridEX1.Columns("sexo").Index) = "F" Then
        Frm_ManteTrabajadores.optMasculino = False
        Frm_ManteTrabajadores.optFemenino = True
    Else
        Frm_ManteTrabajadores.optMasculino = False
        Frm_ManteTrabajadores.optFemenino = False
    End If
    
    If GridEX1.Value(GridEX1.Columns("flg_funcionario").Index) = "S" Then
        Frm_ManteTrabajadores.Option1.Value = True
        Frm_ManteTrabajadores.Option2.Value = False
    Else
        Frm_ManteTrabajadores.Option1.Value = False
        Frm_ManteTrabajadores.Option2.Value = True
    End If
'------------------------------------------------------------------------------------------
'------------------------------------------------------------------------------------------
'-------------------------------------  Nuevos Campos -------------------------------------
'------------------------------------------------------------------------------------------
  
    Frm_ManteTrabajadores.txtCodSctrSalud = RTrim(GridEX1.Value(GridEX1.Columns("Cod_SCTR_Salud").Index))
    Frm_ManteTrabajadores.txtDesSctrSalud = RTrim(GridEX1.Value(GridEX1.Columns("Des_SCTR_Salud").Index))

    Frm_ManteTrabajadores.txtCodNacionalidad = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Pais").Index))
    Frm_ManteTrabajadores.txtDesNacionalidad = RTrim(GridEX1.Value(GridEX1.Columns("DescripcionPais").Index))

    Frm_ManteTrabajadores.txtCodNivelEducativo = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Nivel_Educativo").Index))
    Frm_ManteTrabajadores.txtDesNivelEducativo = RTrim(GridEX1.Value(GridEX1.Columns("DescripcionNEducativo").Index))

    Frm_ManteTrabajadores.txtCodModalidadContrato = RTrim(GridEX1.Value(GridEX1.Columns("Mod_Contrato").Index))
    Frm_ManteTrabajadores.txtDesModalidadContrato = RTrim(GridEX1.Value(GridEX1.Columns("Des_Modalidad").Index))

    Frm_ManteTrabajadores.txtCodVia = RTrim(GridEX1.Value(GridEX1.Columns("cod_via").Index))
    Frm_ManteTrabajadores.txtDesVia = RTrim(GridEX1.Value(GridEX1.Columns("des_via").Index))

    Frm_ManteTrabajadores.txtNombreVia = RTrim(GridEX1.Value(GridEX1.Columns("Nombre_domicilio").Index))
    Frm_ManteTrabajadores.txtNumeroVia = RTrim(GridEX1.Value(GridEX1.Columns("Numero_Domicilio").Index))
    Frm_ManteTrabajadores.txtInterior = RTrim(GridEX1.Value(GridEX1.Columns("Interior_Domicilio").Index))

'optAfiliadoEps
    Frm_ManteTrabajadores.txtCodTipoZona = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Zona").Index))
    Frm_ManteTrabajadores.txtDesTipoZona = RTrim(GridEX1.Value(GridEX1.Columns("Des_Zona").Index))

    Frm_ManteTrabajadores.txtNombreZona = RTrim(GridEX1.Value(GridEX1.Columns("Nom_Zona_Domicilio").Index))
    Frm_ManteTrabajadores.txtReferencia = RTrim(GridEX1.Value(GridEX1.Columns("Referencia_Domicilio").Index))

    Frm_ManteTrabajadores.txtCodDistritoDomicilio = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Ubigeo").Index))
    Frm_ManteTrabajadores.txtDesDistritoDomicilio = DevuelveCampo("Select Dbo.TG_Encuentra_Descripcion_Ubigeo('" & RTrim(GridEX1.Value(GridEX1.Columns("Cod_Ubigeo").Index)) & "')", cCONNECT)
 
    Frm_ManteTrabajadores.txtCodTipoCuenta = RTrim(GridEX1.Value(GridEX1.Columns("Tipo_Cuenta_Deposito").Index))
    Frm_ManteTrabajadores.txtDesTipoCuenta = RTrim(GridEX1.Value(GridEX1.Columns("Des_Cuenta_Deposito").Index))
    
    Frm_ManteTrabajadores.txtCodTipoRemuneracion = RTrim(GridEX1.Value(GridEX1.Columns("Tip_Remuneracion").Index))
    Frm_ManteTrabajadores.txtDesTipoRemuneracion = RTrim(GridEX1.Value(GridEX1.Columns("Des_Remuneracion").Index))
           
    Frm_ManteTrabajadores.txtCodClaseTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("cod_clase_trabajador").Index))
    Frm_ManteTrabajadores.txtDesClaseTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("Des_clase_trabajador").Index))
       
    Frm_ManteTrabajadores.txtCodClaseTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("cod_clase_trabajador").Index))
    Frm_ManteTrabajadores.txtDesClaseTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("Des_clase_trabajador").Index))
    
    If GridEX1.Value(GridEX1.Columns("Flg_Scrt").Index) = "S" Then
        Frm_ManteTrabajadores.optSiSctrSalud.Value = True
    Else
        Frm_ManteTrabajadores.optNoSctrSalud.Value = True
    End If
 
    Frm_ManteTrabajadores.txtCodSctrSalud = RTrim(GridEX1.Value(GridEX1.Columns("cod_sctr_salud").Index))
    Frm_ManteTrabajadores.txtDesSctrSalud = RTrim(GridEX1.Value(GridEX1.Columns("Des_SCTR_Salud").Index))
 
    If GridEX1.Value(GridEX1.Columns("Flg_SCTR_Pension").Index) = "S" Then
        Frm_ManteTrabajadores.optSiSCTRPension.Value = True
    Else
        Frm_ManteTrabajadores.optNoSCTRPension.Value = True
    End If
 
    Frm_ManteTrabajadores.txtCodSctrPension = RTrim(GridEX1.Value(GridEX1.Columns("Cod_SCTR_Pension").Index))
    Frm_ManteTrabajadores.txtDesSctrPension = RTrim(GridEX1.Value(GridEX1.Columns("Des_SCTR_Pension").Index))
  
    If GridEX1.Value(GridEX1.Columns("Flg_Pensionista").Index) = "S" Then
        Frm_ManteTrabajadores.optTrabajadorPensionista.Value = True
    Else
        Frm_ManteTrabajadores.optNoTrabajadorPensionista.Value = True
    End If
 
    Frm_ManteTrabajadores.txtCodTipoPension = RTrim(GridEX1.Value(GridEX1.Columns("cod_TipoPension").Index))
    Frm_ManteTrabajadores.txtDesTipoPension = RTrim(GridEX1.Value(GridEX1.Columns("Des_TipoPension").Index))
 
    If GridEX1.Value(GridEX1.Columns("Flg_Situacion_Eps").Index) = "S" Then
        Frm_ManteTrabajadores.optAfiliadoEps.Value = True
    Else
        Frm_ManteTrabajadores.optNoAfiliadoEps.Value = True
    End If
    Frm_ManteTrabajadores.txtCodSituacionEps = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Situacion_EPS").Index))
    Frm_ManteTrabajadores.txtDesSituacionEps = RTrim(GridEX1.Value(GridEX1.Columns("Des_Situacion_EPS").Index))

'txtCodEps
    If GridEX1.Value(GridEX1.Columns("Flg_ESSALUD_Vida").Index) = "S" Then
        Frm_ManteTrabajadores.optEsSaludVida.Value = True
    Else
        Frm_ManteTrabajadores.optNoEsSaludVida.Value = True
    End If

    If GridEX1.Value(GridEX1.Columns("Flg_Sindicalizado").Index) = "S" Then
        Frm_ManteTrabajadores.optSiSindicalizado.Value = True
    Else
        Frm_ManteTrabajadores.optNoSindicalizado.Value = True
    End If
    
    Frm_ManteTrabajadores.txtCodRegPensi = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Regimen_Pensionario").Index))
    Frm_ManteTrabajadores.txtDesRegPensi = RTrim(GridEX1.Value(GridEX1.Columns("Des_Regimen_Pensionario").Index))
        
    Frm_ManteTrabajadores.txtCodDistritoMuni = RTrim(GridEX1.Value(GridEX1.Columns("Cod_UbigeoM").Index))
    Frm_ManteTrabajadores.txtDesDistritoMuni = DevuelveCampo("Select Dbo.TG_Encuentra_Descripcion_Ubigeo('" & RTrim(GridEX1.Value(GridEX1.Columns("Cod_UbigeoM").Index)) & "')", cCONNECT)
    
    Frm_ManteTrabajadores.txtCodTipoTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Tipo_Trabajador").Index))
    Frm_ManteTrabajadores.txtDesTipoTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("Des_Tipo_Trabajador").Index))
    
    If GridEX1.Value(GridEX1.Columns("Flg_Discapacitado").Index) = "S" Then
        Frm_ManteTrabajadores.optSiDiscapasitado.Value = True
    Else
        Frm_ManteTrabajadores.optNoDiscapasitado.Value = True
    End If
    
    Frm_ManteTrabajadores.txtCodEps = RTrim(GridEX1.Value(GridEX1.Columns("Cod_eps").Index))
    Frm_ManteTrabajadores.txtDesEps = RTrim(GridEX1.Value(GridEX1.Columns("Des_eps").Index))
        
    Frm_ManteTrabajadores.txtEmail = RTrim(GridEX1.Value(GridEX1.Columns("email").Index))
    
    Frm_ManteTrabajadores.txtMontoCreVtaSaldo = DevuelveCampo("select dbo.VT_ENCUENTRA_MONTO_CREDITO('" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "')", cCONNECT)
    
    'Frm_ManteTrabajadores.txtTeleFijo = RTrim(GridEX1.Value(GridEX1.Columns("telefono_fijo").Index))
    
    Frm_ManteTrabajadores.txtTeleFijo = DevuelveCampo("select DBO.CN_Obtiene_Telefono_Fijo_Trabajador_VAsist('" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "')", cCONNECT)
    
    'Frm_ManteTrabajadores.txtTeleCel = RTrim(GridEX1.Value(GridEX1.Columns("telefono_Celular").Index))
    Frm_ManteTrabajadores.txtTeleCel = DevuelveCampo("select DBO.CN_Obtiene_Telefono_Celular_Trabajador_VAsist('" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "')", cCONNECT)
    
    'Frm_ManteTrabajadores.txtTeleEmerg = RTrim(GridEX1.Value(GridEX1.Columns("telefono_Emergencia").Index))
    Frm_ManteTrabajadores.txtTeleEmerg = DevuelveCampo("select DBO.CN_Obtiene_Telefono_Emergencia_Trabajador_VAsist('" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "')", cCONNECT)

    Frm_ManteTrabajadores.txtCodEstadoCivil = DevuelveCampo("select DBO.CN_Obtiene_EstadoCivil_Trabajador_VAsist('" & RTrim(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "')"), cCONNECT)
    Frm_ManteTrabajadores.txtDesEstadoCivil = DevuelveCampo("select Des_EstadoCivil from rh_estado_civil where Cod_EstadoCivil='" & Frm_ManteTrabajadores.txtCodEstadoCivil & "'", cCONNECT)
    
    'Frm_ManteTrabajadores.txtDesEstadoCivil = DevuelveCampo("select Des_EstadoCivil from rh_estado_civil where Cod_EstadoCivil='" & Frm_ManteTrabajadores.txtCodEstadoCivil & "'", cCONNECT)
    
    Frm_ManteTrabajadores.dtpFecIngreso = RTrim(GridEX1.Value(GridEX1.Columns("Fec_Ingreso").Index))
    Frm_ManteTrabajadores.dtpFecCese = RTrim(GridEX1.Value(GridEX1.Columns("Fec_Cese").Index))
    Frm_ManteTrabajadores.dtpFecIngresoOrig = RTrim(GridEX1.Value(GridEX1.Columns("Fec_Ingreso_Original").Index))
    
      'Frm_ManteTrabajadores.FlagRTPS = RTrim(GridEX1.Value(GridEX1.Columns("Flg_Completado").Index))
    
    If Trim(GridEX1.Value(GridEX1.Columns("Flg_Completado").Index)) = "S" Then
        Frm_ManteTrabajadores.ChkRTPS.Value = 1
    Else
        Frm_ManteTrabajadores.ChkRTPS.Value = 0
    End If
    
    '--+------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------+--
    '==> Para la Linea de Produccion
    '--+------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------+--
    With Frm_ManteTrabajadores
        Dim sCodFabrica As String
        Dim sTipoTrabajdor As String
        
        sCodFabrica = Trim(GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index))
        sTipoTrabajdor = Left(Trim(GridEX1.Value(GridEX1.Columns("codigo").Index)), 1)
        strSQL = "select dbo.rh_muestra_linea_produccion_operarios ('" & sCodFabrica & "', '" & sTipoTrabajdor & "')"
        .famLineaDeProduccion.Visible = False
        If DevuelveCampo(strSQL, cCONNECT) = "S" Then
            .famLineaDeProduccion.Visible = True
            .txtCodSector = Trim(GridEX1.Value(GridEX1.Columns("Codigo Sector").Index))
            .txtCodLinea = Trim(GridEX1.Value(GridEX1.Columns("Codigo Linea").Index))
            .txtDescripcionLinea = Trim(GridEX1.Value(GridEX1.Columns("Descripcion Linea").Index))
        End If
    End With
    '--+------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------+--
    Frm_ManteTrabajadores.txtCodEstablecimiento.Text = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Establecimiento").Index))
    Frm_ManteTrabajadores.txtEstablecimiento.Text = RTrim(GridEX1.Value(GridEX1.Columns("Establecimiento").Index))
    Frm_ManteTrabajadores.lblFec_FinContrato = FixNulos(GridEX1.Value(GridEX1.Columns("Fec_Fin_Contrato").Index), vbString)
        
    '--+------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------+--
    '==> Para el CAP
    '--+------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------+--
    Frm_ManteTrabajadores.txtCodArea.Text = Trim(GridEX1.Value(GridEX1.Columns("RH_COD_AREA").Index))
    Frm_ManteTrabajadores.txtDesArea.Text = Trim(GridEX1.Value(GridEX1.Columns("RH_DES_AREA").Index))
    Frm_ManteTrabajadores.txtCodPuesto.Text = Trim(GridEX1.Value(GridEX1.Columns("RH_COD_PUESTO").Index))
    Frm_ManteTrabajadores.txtDesPuesto.Text = Trim(GridEX1.Value(GridEX1.Columns("RH_DES_PUESTO").Index))
    
    Frm_ManteTrabajadores.TxtCod_Planta.Text = Trim(GridEX1.Value(GridEX1.Columns("Cod_Planta").Index))
    Frm_ManteTrabajadores.TxtDes_Planta.Text = Trim(GridEX1.Value(GridEX1.Columns("Des_Planta").Index))
    
    '-----------------PERSONA VULNERABLE---------------------
    If GridEX1.Value(GridEX1.Columns("Flg_persona_vulnerable").Index) = "S" Then
        Frm_ManteTrabajadores.chkPersonaVulnerable.Value = 1
    Else
        Frm_ManteTrabajadores.chkPersonaVulnerable.Value = 0
    End If
    
    '-----------------FECHA FIN SNP---------------------
    Frm_ManteTrabajadores.DTPFechaFinSNP = GridEX1.Value(GridEX1.Columns("Fec_Fin_SNP_Sunat").Index)
    
    '-----------------FECHA EMISION DNI---------------------
    Frm_ManteTrabajadores.dtpFechaEmisionDNI = GridEX1.Value(GridEX1.Columns("Fec_Emision_DocIde").Index)
    
    '-----------------PERSONA CON PLANILLA INTEGRAL---------------------
    If GridEX1.Value(GridEX1.Columns("Flg_Planilla_Integral").Index) = "S" Then
        Frm_ManteTrabajadores.chkPlanIntegral.Value = 1
    Else
        Frm_ManteTrabajadores.chkPlanIntegral.Value = 0
    End If
    
    Frm_ManteTrabajadores.Show 1
    
    mostrar
    
Case "VACACIONES"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Detalle_Vacaciones.Stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
    Frm_Detalle_Vacaciones.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
    Frm_Detalle_Vacaciones.Scod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
    'Frm_Detalle_Vacaciones.mostrar
    
    Frm_Detalle_Vacaciones.Show 1
    
    
Case "IMPRIMIRSUBSIDIOS"

    Load frmReporte_ResumenSubsidios
    frmReporte_ResumenSubsidios.Cod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) 'Me.Txtcod_Fabrica.Text
    frmReporte_ResumenSubsidios.tipo_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) 'Me.Txt_Tipo.Text
    frmReporte_ResumenSubsidios.Cod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) 'Me.TxtCod_Trabajador.Text
    frmReporte_ResumenSubsidios.fecha_ingreso = Me.GridEX1.Columns("Fec_Ingreso").Caption = "FecIngreso"
    
    
    frmReporte_ResumenSubsidios.Show vbModal
    Set frmReporte_ResumenSubsidios = Nothing

Case "SALIR"
    Unload Me
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    frmImprime.Visible = True
    Me.optTrabajadores.SetFocus
    'Reporte
Case "IMPCONCEPTOSFIJOS"
If Txtcod_Fabrica.Text = "" Or Txt_Tipo.Text = "" Then
    Exit Sub
Else
    ReporteImpresionConceptosFijos
    'MsgBox ("ReporteImpresionConceptosFijos")
 
End If

Case "IMPRIMIRFICHA"
    If GridEX1.RowCount = 0 Then Exit Sub
'    ImprimirFicha
    FichaPDF
    
Case "NTRABAJADOR"
        Dim frmNuevTrab As New frmNuevoTrabajador
        If Txtcod_Fabrica <> "" Then
         frmNuevTrab.Txtcod_Fabrica = Txtcod_Fabrica
         frmNuevTrab.TxtNom_Fabrica = TxtNom_Fabrica
        End If
        If Txt_Tipo <> "" Then
         frmNuevTrab.Txt_TipoPs = Txt_Tipo
         frmNuevTrab.Txt_DesPs = Txt_Planilla
        End If
        frmNuevTrab.Show 1
        Set frmNuevTrab = Nothing
        
        mostrar
Case "MTRABAJADOR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Me.dtpFecIngreso = Trim(GridEX1.Value(GridEX1.Columns("Fec_Ingreso").Index))
    Me.dtpFecCese = IIf(IsNull(Trim(GridEX1.Value(GridEX1.Columns("Fec_Cese").Index))), Trim(GridEX1.Value(GridEX1.Columns("Fec_Por_Cesar").Index)), Trim(GridEX1.Value(GridEX1.Columns("Fec_Cese").Index)))
    Me.txt_AmTrabajador = Trim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index))
    Me.txt_ApTrabajador = Trim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index))
    Me.txt_NoTrabajador = Trim(GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index))
    Me.Dtcontrato = GridEX1.Value(GridEX1.Columns("Fec_Fin_Contrato").Index)
    Me.txtCod_MotivoCese = GridEX1.Value(GridEX1.Columns("Cod_Motivo_cese").Index)
    Me.txtDes_MotivoCese = GridEX1.Value(GridEX1.Columns("DES_Motivo_cese").Index)
    txtReloj = GridEX1.Value(GridEX1.Columns("nro_docide").Index)
    Me.fraModificaNombres.Visible = True
    
    ImgEPS.Visible = False
    If GridEX1.Value(GridEX1.Columns("Flg_Situacion_Eps").Index) = "S" Then
        ImgEPS.Visible = True
    End If
    
    Me.txt_ApTrabajador.SetFocus
End Select
End Sub



Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
    Case "ACEPTAR"
        If Me.optTrabajadores.Value = True Then
            Reporte
        Else
            ReporteDH
        End If
    Case "CANCELAR"
        Me.frmImprime.Visible = False
 End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim rposi As Boolean
Dim clave As String
 Select Case ActionName
    Case "GUARDAR"
    
        Dim valida_cese As String

        If Len(Trim(txtCod_MotivoCese.Text)) <> 0 Then
            valida_cese = verifica_convenio_vigente
            If Len(Trim(valida_cese)) > 0 Then
                MsgBox "El trabajador seleccionado tiene CONVENIO VIGENTE : " & Chr(13) & valida_cese, vbInformation, ""
            End If
        End If
        
        If Validar_MotivoCese = False Then
           MsgBox "Debe ingresar un Motivo de Cese válido", vbCritical, "Error:"
           Exit Sub
        End If
        
        If ExisteCampo("TIP_TRABAJADOR +'-'+ COD_TRABAJADOR", "RH_LIQUIDACIONES", GridEX1.Value(GridEX1.Columns("CODIGO").Index), cCONNECT) Then
            MsgBox "El trabajador tiene una liquidación generada ", vbInformation, ""
            Exit Sub
        End If
        
        GrabarM
        Me.fraModificaNombres.Visible = False
        clave = GridEX1.Value(GridEX1.Columns("clave").Index)
        mostrar
        rposi = GridEX1.Find(GridEX1.Columns("clave").Index, jgexGreaterThanOrEqualTo, clave)
    Case "CANCELAR"
        Me.fraModificaNombres.Visible = False
 End Select
End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim SCODTRAB As String, STIPO As String, SCODFRABRICA As String
    Dim oFoto As New frmMuestraFoto
    Dim sRuta As String
    Select Case ActionName
        Case "CONFIJOS_LIBRE"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_Detalle_Conceptos_Libre.STIPO = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            Frm_Detalle_Conceptos_Libre.Stip_planilla = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            Frm_Detalle_Conceptos_Libre.Stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            Frm_Detalle_Conceptos_Libre.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
            Frm_Detalle_Conceptos_Libre.Scod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            Frm_Detalle_Conceptos_Libre.Caption = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) & " " & GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) & " " & GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index)
            Frm_Detalle_Conceptos_Libre.mostrar
            Frm_Detalle_Conceptos_Libre.Show 1
        Case "FOTODUPLI"
          ' frmCodigoTrab.Show
           
           If GridEX1.RowCount = 0 Then Exit Sub
            STIPO = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            SCODTRAB = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
            SCODFRABRICA = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            
            frmGenerarCodigo.STIPO = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            frmGenerarCodigo.SCODTRAB = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
            frmGenerarCodigo.SCODFRABRICA = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            
            strSQL = "SELECT cod_fotocheck FROM TG_Operario where cod_fabrica= '" & SCODFRABRICA & "' and tip_trabajador='" & STIPO & "' and cod_trabajador= '" & SCODTRAB & "'"
            frmGenerarCodigo.TXTBARRA.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        
            frmGenerarCodigo.Show 1
        Case "REINGPERSO"
            ReingresoPersonal
        Case "INCENTIVOSFIJOS"
            If GridEX1.RowCount = 0 Then Exit Sub
            frmIncentivosFijos.strCod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            frmIncentivosFijos.strTip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            frmIncentivosFijos.strCod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
            frmIncentivosFijos.strTrabajador = Trim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)) + " " + Trim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)) + ", " + Trim(GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index))
            frmIncentivosFijos.Show 1
        Case "CENTROCOSTO"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_CambioCentroCosto.strCod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            Frm_CambioCentroCosto.strTip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            Frm_CambioCentroCosto.strCod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
        '    Frm_CambioCentroCosto.txtCodSector = Trim(GridEX1.Value(GridEX1.Columns("Codigo Sector").Index))
        '    Frm_CambioCentroCosto.txtCodLinea = Trim(GridEX1.Value(GridEX1.Columns("Codigo Linea").Index))
        '    Frm_CambioCentroCosto.txtDescripcionLinea = Trim(GridEX1.Value(GridEX1.Columns("Descripcion Linea").Index))
            Frm_CambioCentroCosto.Txt_Centro = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Cencost").Index))
            Frm_CambioCentroCosto.Txt_Descosto = RTrim(GridEX1.Value(GridEX1.Columns("Costo").Index))
            strSQL = "select dbo.rh_muestra_linea_produccion_operarios ('" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "', '" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "')"
            Frm_CambioCentroCosto.famLineaDeProduccion.Visible = False
                If DevuelveCampo(strSQL, cCONNECT) = "S" Then
                    Frm_CambioCentroCosto.famLineaDeProduccion.Visible = True
                    Frm_CambioCentroCosto.txtCodSector = Trim(GridEX1.Value(GridEX1.Columns("Codigo Sector").Index))
                    Frm_CambioCentroCosto.txtCodLinea = Trim(GridEX1.Value(GridEX1.Columns("Codigo Linea").Index))
                    Frm_CambioCentroCosto.txtDescripcionLinea = Trim(GridEX1.Value(GridEX1.Columns("Descripcion Linea").Index))
                End If
            Frm_CambioCentroCosto.Show 1
            mostrar
        Case "CAMBIOCARGO"
            If GridEX1.RowCount = 0 Then Exit Sub
            
             sCodigo_Area = GridEX1.Value(GridEX1.Columns("RH_COD_AREA").Index)
            
            If Trim(sCodigo_Area) = "" Then
                MsgBox "Primero debe ingresar el Area Cap", vbCritical, "Atención"
                Exit Sub
             End If
            
'            GridEX1.Value(GridEX1.Columns("RH_COD_AREA").Index
            
            Frm_CambioCargo.sTCodigo_Area = GridEX1.Value(GridEX1.Columns("RH_COD_AREA").Index)
            Frm_CambioCargo.strCod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            Frm_CambioCargo.strDes_Fabrica = Trim(TxtNom_Fabrica.Text)
            Frm_CambioCargo.strTip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            Frm_CambioCargo.strCod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
            Frm_CambioCargo.Txt_Cargo = RTrim(GridEX1.Value(GridEX1.Columns("Cargo").Index))
            Frm_CambioCargo.Txt_Codcargo = RTrim(GridEX1.Value(GridEX1.Columns("cod_Ocupacion").Index))
           
            Call BuscaCombo1(GridEX1.Value(GridEX1.Columns("Cod_Categoria").Index), 2, Frm_CambioCargo.cboCategoria)
            
            
            Frm_CambioCargo.Show 1
            If Frm_CambioCargo.blnCancel = False Then Call mostrar
        Case "RECWRAP"
            If GridEX1.RowCount = 0 Then Exit Sub
            fraRecibioCharlaWrap.Visible = True
            GridEX1.Enabled = False
            chkRecibioCharlaWrap.Value = IIf(GridEX1.Value(GridEX1.Columns("Charla").Index) = "S", 1, 0)
            chkRecibioCharlaWrap.SetFocus
        Case "IMPTRABSINCHAWRAP"
            Call ImprimirTrabajadoresSinWRAP
        Case "CARGACTS"
            FrmCargaCuentasHaberes_cts.Show 1
        Case "CAMBPROPU"
            If GridEX1.RowCount = 0 Then Exit Sub
            fraCambiosPropuestos.Visible = True
            GridEX1.Enabled = False
            Frame1.Enabled = False
            Txt_Centro2.Text = RTrim(GridEX1.Value(GridEX1.Columns("Cod_CenCost_Propuesto").Index))
            Txt_Descosto2.Text = RTrim(GridEX1.Value(GridEX1.Columns("Costo_Propuesto").Index))
            txtCodEstablecimiento.Text = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Establecimiento_Propuesto").Index))
            txtEstablecimiento.Text = RTrim(GridEX1.Value(GridEX1.Columns("Establecimiento_Propuesto").Index))
            Txt_Codcargo.Text = RTrim(GridEX1.Value(GridEX1.Columns("Establecimiento_Propuesto").Index))
            Txt_Codcargo.Text = RTrim(GridEX1.Value(GridEX1.Columns("cod_ocupacion_Propuesto").Index))
            Txt_Cargo.Text = RTrim(GridEX1.Value(GridEX1.Columns("Cargo_Propuesto").Index))
            Txt_Centro2.SetFocus
        Case "REFOTO"
        
            If MsgBox("Esta seguro de generar los codigos de fotocheck?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub

            GENERAR_FOTOCHECK
        Case "NIBELARSUELDOSBASICO"
            frmNivelaSueldosbasicos.Cargar Txt_Tipo.Text, Txt_Planilla.Text
            frmNivelaSueldosbasicos.Show 1
        Case "CARGARFOTO"
            If GridEX1.RowCount < 1 Then Exit Sub
            
            strSQL = "SELECT  RutaFotoTrabajadores From RH_Control"
            sRuta = DevuelveCampo(strSQL, cCONNECT)
            
            With oFoto
                .sFoto = sRuta & IIf(Trim(GridEX1.Value(GridEX1.Columns("Nro_docIde").Index)) = "", "NoImagen", Trim(GridEX1.Value(GridEX1.Columns("Nro_docIde").Index))) & ".jpg"
                .sNoFoto = sRuta & "NoImagen.jpg"
                Set .oParent = Me
                .Caption = Trim(GridEX1.Value(GridEX1.Columns("Codigo").Index)) & " / " & Trim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)) & " " & Trim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)) & ", " & Trim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
                .sCarga = "1" 'indico q permita cargar imagenes
                .sDni = Trim(GridEX1.Value(GridEX1.Columns("Nro_docIde").Index))
                .sRuta = sRuta
                .Cargar
                .Show 1
            End With
            
        Case "VERFOTO"
            If GridEX1.RowCount < 1 Then Exit Sub
            
            strSQL = "SELECT  RutaFotoTrabajadores From RH_Control"
            sRuta = DevuelveCampo(strSQL, cCONNECT)
            
            With oFoto
                .sFoto = sRuta & IIf(Trim(GridEX1.Value(GridEX1.Columns("Nro_docIde").Index)) = "", "NoImagen", Trim(GridEX1.Value(GridEX1.Columns("Nro_docIde").Index))) & ".jpg"
                .sNoFoto = sRuta & "NoImagen.jpg"
                Set .oParent = Me
                .Caption = Trim(GridEX1.Value(GridEX1.Columns("Codigo").Index)) & " / " & Trim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)) & " " & Trim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)) & ", " & Trim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
                .sCarga = "0" 'indico q no permita cargar imagenes
                .sDni = Trim(GridEX1.Value(GridEX1.Columns("Nro_docIde").Index))
                .sRuta = sRuta
                .Cargar
                .Show 1
            End With
            
    Case "DATADI"
        If GridEX1.RowCount > 0 Then
            Dim tip, cod As String
            tip = Left(Trim(GridEX1.Value(GridEX1.Columns("Codigo").Index)), 1)
            cod = Right(Trim(GridEX1.Value(GridEX1.Columns("Codigo").Index)), 4)
            If GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) <> "" And GridEX1.Value(GridEX1.Columns("Codigo").Index) <> "" Then
                With FrmDatosAdicionales
                    .Pfabrica = Trim(GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index))
                    .Ptiptra = tip
                    .Pcodtra = cod
                    .Caption = "Datos Adicionales de " & tip & "-" & cod
                    Row = GridEX1.Row
                    .Show 1
                
                    mostrar
                    GridEX1.Row = Row
                    GridEX1.SelectionStyle = jgexEntireRow
                End With
            Else
                MsgBox "Debe elegir un trabajador.", vbExclamation, "Mensaje"
            End If
        Else
            MsgBox "Debe elegir un trabajador.", vbExclamation, "Mensaje"
        End If
    
    Case "HTRABAJADOR"
    
    Dim frmNuevTrabHon As New frmNuevoTrabajadorHonorario
        If Txtcod_Fabrica <> "" Then
         frmNuevTrabHon.Txtcod_Fabrica = Txtcod_Fabrica
         frmNuevTrabHon.TxtNom_Fabrica = TxtNom_Fabrica
        End If
'        If Txt_Tipo <> "" Then
'         frmNuevTrabHon.Txt_TipoPs = Txt_Tipo
'         frmNuevTrabHon.Txt_DesPs = Txt_Planilla
'        End If
        frmNuevTrabHon.Show 1
        Set frmNuevTrabHon = Nothing
        
        mostrar
        
    Case "EXPORTAR_CSV"
        Call Genera_CSV
        
    Case "EXPORTAR_XLS"
        Call ExportarXLS
        'Call Genera_XLS
    
    Case "POR_AFILIAR_AFP"
        Call PorAfiliarAFP
    End Select
End Sub

Sub Genera_CSV()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC RH_TRABAJADORES_GENERA_CSV"
    
Call ExecuteSQL(cCONNECT, strSQL)

MsgBox "Archivo Generado Correctamente.." & vbCrLf & "Ubicacion : C:\CargaMasiva\Contactos.csv"

Unload Me
          
Exit Sub
hand:
    ErrorHandler err, "Genera CSV"
End Sub

Sub Genera_XLS()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC RH_TRABAJADORES_GENERA_XLS"
    
Call ExecuteSQL(cCONNECT, strSQL)

MsgBox "Archivo Generado Correctamente.." & vbCrLf & "Ubicacion : C:\CargaMasiva\Contactos.xls"

Unload Me
          
Exit Sub
hand:
    ErrorHandler err, "Genera XLS"
End Sub

Sub GENERAR_FOTOCHECK()
Dim I As Long
On Error GoTo errEliminar

For I = 1 To GridEX1.RowCount
    GridEX1.Row = I
        strSQL = "RH_UP_FOTOCHECK_TRABAJADOR_NUEVO '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & _
                Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "'"
    
        ExecuteCommandSQL cCONNECT, strSQL

    GridEX1.MoveNext
Next
'Unload Me

Exit Sub
errEliminar:
    ErrorHandler err, "Eliminar"
End Sub
Sub ReingresoPersonal()
On Error GoTo errx
Dim strSQL As String
Dim adoRs As Recordset
'If txtDNI.Text = "" Then Exit Sub
fraReingreso.Visible = True
lstMensajes.Clear
lblMensaje.Caption = ""
strSQL = " EXEC RH_Valida_Reingreso_Personal '" & Txtcod_Fabrica.Text & "' ,'" & txtDNI.Text & "','1'"
Set adoRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
If adoRs.State <> adStateClosed Then
    If adoRs.RecordCount = 0 Then
        lblMensaje.Caption = "Reingreso Aceptado"
        lblMensaje.ForeColor = &H8000&
        Exit Sub
    End If
    adoRs.MoveFirst
    Do While Not adoRs.EOF
        lblMensaje.Caption = "Reingreso NO ACEPTADO"
        lblMensaje.ForeColor = &HFF&
        lstMensajes.AddItem (adoRs(0).Value)
        adoRs.MoveNext
    Loop
End If
Exit Sub
errx:
  lblMensaje.Caption = "Reingreso NO ACEPTADO"
  lblMensaje.ForeColor = &HFF&
  ErrorHandler err, "REINGRESO DE PERSONAL"
End Sub

Private Sub FunctButt6_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    If RecibioCharlaWrap Then
        GridEX1.Enabled = True
        fraRecibioCharlaWrap.Visible = False
        clave = GridEX1.Value(GridEX1.Columns("clave").Index)
        mostrar
        rposi = GridEX1.Find(GridEX1.Columns("clave").Index, jgexGreaterThanOrEqualTo, clave)
        
        
    End If
Case "CANCELAR"
    GridEX1.Enabled = True
    fraRecibioCharlaWrap.Visible = False
End Select
End Sub
Private Function RecibioCharlaWrap() As Boolean
On Error GoTo hand
        strSQL = "EXEC rh_actualiza_recibio_charla_wrap  '" & _
        GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & _
        Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & _
        Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & _
        IIf(chkRecibioCharlaWrap.Value = 1, "S", "N") & "'"

    
Call ExecuteSQL(cCONNECT, strSQL)
RecibioCharlaWrap = True
          
Exit Function
hand:
RecibioCharlaWrap = False
    ErrorHandler err, "Recibio Charla Wrap"
End Function
Private Function CambiosPropuestos() As Boolean
On Error GoTo hand
        strSQL = "EXEC rh_CambiosPropuestos  '" & _
        GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & _
        Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & _
        Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & Txt_Centro2.Text & "','" & txtCodEstablecimiento.Text & "','" & Txt_Codcargo.Text & "'"

    
Call ExecuteSQL(cCONNECT, strSQL)

CambiosPropuestos = True
Exit Function
hand:
    ErrorHandler err, "Cambios Propuestos"
    CambiosPropuestos = False
End Function

Private Sub Option1_Click()
sOpcion = "1"
TxtTip_Trabajador = ""
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""

If Txtcod_Fabrica.Enabled Then
    Txtcod_Fabrica.SetFocus
Else
    Txt_Tipo.SetFocus
End If
End Sub

Private Sub Option2_Click()
sOpcion = "2"
If Txtcod_Fabrica.Enabled Then
    Me.Txtcod_Fabrica.SetFocus
Else
    TxtTip_Trabajador.SetFocus
End If
End Sub

Private Sub Option3_Click()
sOpcion = "3"
If Txtcod_Fabrica.Enabled Then
    Txtcod_Fabrica.SetFocus
Else
    Txt_Centro.SetFocus
End If
End Sub

Private Sub Option5_Click()

sOpcion = "5"

    txtgeneral.SetFocus

End Sub

Private Sub Option4_Click()
sOpcion = "4"
If Txtcod_Fabrica.Enabled Then
    Txtcod_Fabrica.SetFocus
Else
    txtDNI.SetFocus
End If
End Sub

Private Sub txt_AmTrabajador_GotFocus()
SelectionText txt_AmTrabajador
End Sub

Private Sub txt_AmTrabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.txt_NoTrabajador.SetFocus
End If
End Sub

Private Sub txt_ApTrabajador_GotFocus()
SelectionText txt_ApTrabajador
End Sub

Private Sub txt_ApTrabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.txt_AmTrabajador.SetFocus
End If
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    If Txt_Centro.Text = "" Then
        BuscaCosto 2
    End If
    FunctButt1.SetFocus
End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
    FunctButt1.SetFocus
End If
End Sub

Private Sub txt_NoTrabajador_GotFocus()
SelectionText txt_NoTrabajador
End Sub

Private Sub txt_NoTrabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.FunctButt4.SetFocus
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
        If Txt_Tipo <> "" And Option2 Then TxtTip_Trabajador.SetFocus
        If Txt_Tipo <> "" And Option1 Then Me.FunctButt1.SetFocus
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
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    If sOpcion = 1 Then FunctButt1.SetFocus
                    If sOpcion = 2 Then TxtTip_Trabajador.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Sub mostrar()

On Error GoTo Fin
Dim porcesar As String
porcesar = "N"

If Me.chkporcesar.Value = 1 Then
    porcesar = "S"
End If

strSQL = "rh_Muestra_Trabajadores '" & sOpcion & "','" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Txt_Centro & "','" & vusu & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & IIf(Chk_Cesados, "S", "N") & "','" & IIf(chkFiltrarRTPS, "N", "S") & "','" & txtDNI.Text & "','" & Trim(txtgeneral.Text) & "','" & porcesar & "','S','" & dtpFechaIni.Value & "','" & dtpFechaFin.Value & "'"

strSQLReporte = strSQL

If sOpcion = "5" And Len(Trim(Txt_Tipo)) = 0 Then
   strSQLReporte = "rh_Muestra_Trabajadores '" & sOpcion & "','" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Txt_Centro & "','" & vusu & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & IIf(Chk_Cesados, "S", "N") & "','" & IIf(chkFiltrarRTPS, "N", "S") & "','" & txtDNI.Text & "','" & Trim(txtgeneral.Text) & "','" & porcesar & "','N','" & dtpFechaIni.Value & "','" & dtpFechaFin.Value & "'"
End If

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.SetFocus

GridEX1.Columns("Cod_CENCOST").Width = 0
GridEX1.Columns("Cod_afp").Width = 0
GridEX1.Columns("Cod_Banco_Deposito").Width = 0
GridEX1.Columns("Cod_Banco_Deposito_Cts").Width = 0
GridEX1.Columns("Cod_TipoDocIde").Width = 0
GridEX1.Columns("Cod_Ocupacion").Width = 0
GridEX1.Columns("Codigo_categoria").Width = 0
GridEX1.Columns("clave").Width = 0

GridEX1.FrozenColumns = 7
GridEX1.Columns("Cod_Fabrica").Width = 350
GridEX1.Columns("Cod_Fabrica").Caption = "Fábrica"
GridEX1.Columns("Cod_Fabrica").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Codigo").Width = 650
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Apellido_Paterno").Width = 1200
GridEX1.Columns("Apellido_Paterno").Caption = "Apel Paterno"
GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Apellido_Materno").Width = 1200
GridEX1.Columns("Apellido_Materno").Caption = "Apel Materno"
GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Nombre_Trabajador").Width = 1500
GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Fec_Ingreso").Width = 1150
GridEX1.Columns("Fec_Ingreso").Caption = "FecIngreso"
GridEX1.Columns("Fec_Ingreso").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Fec_Cese").Width = 1150
GridEX1.Columns("Fec_Cese").Caption = "Fec_Cese"
GridEX1.Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("AFP").Width = 1200
GridEX1.Columns("AFP").Caption = "AFP"
GridEX1.Columns("AFP").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Costo").Width = 2000
GridEX1.Columns("Costo").Caption = "Centro Costo"
GridEX1.Columns("Costo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Flg_Snp").Width = 500
GridEX1.Columns("Flg_Snp").Caption = "SNP"
GridEX1.Columns("Flg_Snp").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("FLG_JUBILADO").Width = 500
GridEX1.Columns("FLG_JUBILADO").Caption = "JUB"
GridEX1.Columns("FLG_JUBILADO").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("FLG_AFP").Width = 500
GridEX1.Columns("FLG_AFP").Caption = "AFP"
GridEX1.Columns("FLG_AFP").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Flg_PorAfiliar").Width = 800
GridEX1.Columns("Flg_PorAfiliar").Caption = "POR AFILIAR"
GridEX1.Columns("Flg_PorAfiliar").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Condicion").Width = 1500
GridEX1.Columns("Condicion").Caption = "Condicion"
GridEX1.Columns("Condicion").HeaderAlignment = jgexAlignCenter

Txt_Cantidad = GridEX1.Value(GridEX1.Columns("Trabajadores").Index)
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Public Sub BuscaCosto(Opcion As String)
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
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 1000
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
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
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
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


Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" And sOpcion = "1" Then
         Txt_Tipo.SetFocus
    ElseIf Me.Txtcod_Fabrica <> "" And sOpcion = "2" Then
        Me.TxtTip_Trabajador.SetFocus
    ElseIf Me.Txtcod_Fabrica <> "" And sOpcion = "3" Then
        Me.Txt_Centro.SetFocus
    End If
End If

End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    FunctButt1.SetFocus
End If

End Sub


Private Sub txtgeneral_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        FunctButt1.SetFocus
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
    codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(codigo) <> "" Then
    TxtTip_Trabajador.Text = codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtTip_Trabajador = UCase(TxtTip_Trabajador)
    TxtCod_Trabajador.SetFocus
End If

End Sub
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, sRuta As String

    If MsgBox("Imprimir utilizando Microsoft Excel?", vbQuestion + vbYesNo, "Imprimir Datos Empleados") = vbYes Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open App.Path & "\RptMatriz_Empleados.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "REPORTE", strSQLReporte, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipo)
    Else
        sRuta = vRuta & "\RptMatriz_Empleados.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = sRuta
        oo.OfficeDocumentSheet = Replace(sRuta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        
        oo.Run strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipo)
    End If
    Set oo = Nothing
Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub



Sub ReporteImpresionConceptosFijos()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim SQL As String, sRuta As String
SQL = "exec RH_MUESTRA_CONCEPTOS_FIJOS   '" & Txtcod_Fabrica.Text & "' , '" & Txt_Tipo.Text & "'"
    
    If MsgBox("¿Imprimi usando Microsoft Excel?", vbQuestion + vbYesNo, "Conceptos Fijos") = vbYes Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open App.Path & "\RptListadoCostosFijos.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "REPORTE", SQL, cCONNECT
    Else
        sRuta = vRuta & "\RptListadoCostosFijos.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = sRuta
        oo.OfficeDocumentSheet = Replace(sRuta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "REPORTE"
        
        oo.Run SQL, cCONNECT
    End If
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Sub ReporteF()
On Error GoTo ErrorImpresion
Dim oo As Object

    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptFichaTrabajador.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipo)
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub



Private Sub ImprimirFicha()
Dim strCadena As String, Rs As New ADODB.Recordset, strSQL As String
Dim oPrint As LibraryVB.clsPrintFile
Dim mRs As ADODB.Recordset
Dim iLinDet  As Integer
On Error GoTo ErrorHandler
Dim X As Integer
Dim Z As Double

Z = 0
Set oPrint = New clsPrintFile

Open "c:\workarea\FichaTrabajador.txt" For Output As #1

  strSQL = "RH_Imprimir_Ficha_Trabajador '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & vusu & "'"


  Set Rs = GetRecordset(cCONNECT, strSQL)

  With Rs

  Plin Chr(15) & "   "
  Lineas 1
  strCadena = "   " & "*Empresa : " & Me.TxtNom_Fabrica & "                       *Fecha : " & Date
  Plin strCadena
  
  Plin "   " & "______________________________________________________________________________________________________"
    
  strCadena = "   " & "*Codigo : " & Rs!codigo
  Plin strCadena
  strCadena = "   " & "*Apellidos y Nombres : " & Rs!Apellido_Paterno & "  " & Rs!Apellido_Materno & "," & Rs!Nombre_Trabajador
  Plin strCadena
  strCadena = "   " & "*Tipo Documento  : " & Rs!Tipo_Documento & "   " & "*Documento  : " & Rs!nro_docide
  Plin strCadena
  strCadena = "   " & "*Tipo de Trabajador : " & Rs!Des_Tipo_Trabajador
  Plin strCadena
  strCadena = "   " & "*Fe.Ingreso Orig. : " & Rs!fec_ingreso_original & "   " & "*Fec.Ingreso : " & Rs!fec_ingreso & "   " & "*Fec.cese : " & Rs!fec_cese
  Plin strCadena
  
  
  Plin "   " & "______________________________________________________________________________________________________"
  
  strCadena = "   " & "*Sexo : " & Rs!Sexo & "   "
  Plin strCadena
  strCadena = "   " & "*Estado Civil : " & DevuelveCampo("select Des_EstadoCivil from rh_estado_civil where Cod_EstadoCivil='" & Rs!cod_EstadoCivil & "'", cCONNECT)
  Plin strCadena
  strCadena = "   " & "*Fecha Nacimiento : " & Rs!Fec_Nacimiento
  Plin strCadena
  strCadena = "   " & "*Centro Costo : " & Rs!COSTO
  Plin strCadena
  strCadena = "   " & "*Cargo : " & Rs!Cargo
  Plin strCadena
  
  strCadena = "   " & "*Autogenerado : " & Rs!autogenerado
  Plin strCadena
  strCadena = "   " & "*Derecho Hab. : " & DevuelveCampo("select dbo.rh_DerechoHabienteHijos('D','" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "')", cCONNECT) & "     " & "*Hijos. : " & DevuelveCampo("select dbo.rh_DerechoHabienteHijos('H','" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "')", cCONNECT) & "     " & "*Asig Fam : " & IIf(DevuelveCampo("select dbo.Rh_Obtiene_AsigFamiliar('" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "',GETDATE())", cCONNECT) > 0, "S", "N")
  Plin strCadena
  strCadena = "   " & "*Tel.Fijo : " & Rs!Telefono_Fijo & "   " & "*Tel.Celular : " & Rs!Telefono_Celular & "   " & "*Tel.Emergencia : " & Rs!Telefono_Emergencia
  Plin strCadena
  Plin "   " & "______________________________________________________________________________________________________"
  

  
  strCadena = "   " & "*Tip.Via : " & Rs!des_via
  Plin strCadena
  strCadena = "   " & "*Nom.Via : " & Rs!Nombre_domicilio
  Plin strCadena
  strCadena = "   " & "*Nro.Via : " & Rs!Numero_Domicilio & "   " & "*Interior : " & Rs!Interior_Domicilio
  Plin strCadena
  
  strCadena = "   " & "*Tip.Zona : " & Rs!Des_Zona
  Plin strCadena
  strCadena = "   " & "*Nom.Zona : " & Rs!Nom_Zona_Domicilio
  Plin strCadena
  strCadena = "   " & "*Referencia : " & Rs!Referencia_Domicilio
  Plin strCadena
  strCadena = "   " & "*Distrito : " & DevuelveCampo("Select Dbo.TG_Encuentra_Descripcion_Ubigeo('" & Rs!Cod_Ubigeo & "')", cCONNECT)
  Plin strCadena
  Plin "   " & "------------------------------------------------------------------------------------------------------"
  

  
  strCadena = "   " & "*Sis.Pensiones : " & Rs!flg_Afp
  Plin strCadena
  If Rs!flg_Afp = "S" Then
      strCadena = "   " & "*Cuspp : " & RTrim(Rs!cod_cuspp) & "       " & "*Afp : " & RTrim(Rs!afp) & "       " & "*Fec.Afiliacion : " & RTrim(Rs!fec_Afiliacion_AFP)
      Plin strCadena
  End If
  strCadena = "   " & "*Banco Depos. : " & Rs!Banco_Deposito
  Plin strCadena
  strCadena = "   " & "*Cuenta Deposito: " & Rs!Cod_Cuenta_Deposito
  Plin strCadena
  strCadena = "   " & "*Tipo.Cuenta Deposito: " & Rs!Des_Cuenta_Deposito
  Plin strCadena

  strCadena = "   " & "*Banco Deposito CTS : " & Rs!Banco_cts
  Plin strCadena
  strCadena = "   " & "*Cuenta CTS : " & Rs!Cod_Cuenta_Cts
  Plin strCadena
  strCadena = "   " & "*Moneda : " & DevuelveCampo("select Nom_Moneda from tg_moneda where cod_moneda='" & Rs!Cod_Moneda & "'", cCONNECT)
  Plin strCadena
  
  Plin "   " & "------------------------------------------------------------------------------------------------------"
  
  strCadena = "   " & "*Categoria : " & "   " & DevuelveCampo("select Descripcion from Rh_Categoria_Personal where Codigo_Categoria='" & Codigo_Categoria & "'", cCONNECT)
  Plin strCadena
  strCadena = "   " & "*Condicion : " & "   " & DevuelveCampo("select Descripcion from Rh_Condicion_Trabajador where CodTipoTraba='" & CodTipoTraba & "'", cCONNECT)
  Plin strCadena
  strCadena = "   " & "*Tipo.Remunerac. : " & Rs!Des_Remuneracion
  'Plin strCadena
  strCadena = strCadena & "   " & "*Quincena : " & Rs!Sueldo_Opcional
  Plin strCadena
  strCadena = "   " & "*Clase Trabajador : " & Rs!Des_clase_trabajador
  Plin strCadena
  strCadena = "   " & "*Funcionario : " & Rs!flg_funcionario
  Plin strCadena
  
  Plin "   " & "------------------------------------------------------------------------------------------------------"
  
  strCadena = "   " & "*SCTR Salud : " & Rs!Flg_Scrt
  'Plin strCadena
  If Rs!Flg_Scrt = "S" Then
      strCadena = strCadena & "     " & "*Des. SCTR Salud : " & Rs!Des_SCTR_Salud
      Plin strCadena
  End If
  
  strCadena = "   " & "*SCTR Pension : " & Rs!Flg_Pensionista
  'Plin strCadena
  If Rs!Flg_Scrt = "S" Then
      strCadena = strCadena & "   " & "*Des. SCTR Pensión : " & Rs!Des_TipoPension
      Plin strCadena
  End If
  
  strCadena = "   " & "*Trabajador Pensionista : " & Rs!Flg_Pensionista
  Plin strCadena
  If Rs!Flg_Pensionista = "S" Then
      strCadena = "*Des. Tipo Pension : " & Rs!Des_TipoPension & "   " & "*Reg. Pensionario : " & Rs!Des_Regimen_Pensionario
      Plin strCadena
  End If
  
  strCadena = "   " & "*Afiliado a EPS : " & Rs!Flg_Situacion_Eps
  Plin strCadena
  If Rs!Flg_Situacion_Eps = "S" Then
      strCadena = "*Situacion EPS : " & Rs!Des_Situacion_EPS & "   " & "*EPS : " & Rs!Des_eps
      Plin strCadena
  Else
      strCadena = "   " & "*Situacion NO EPS : " & Rs!Des_Situacion_EPS
  End If
  
  
  Plin "   " & "------------------------------------------------------------------------------------------------------"
  

  strCadena = "   " & "*Nacionalidad : " & Rs!DescripcionPais & "   " & "*Muni.Ins.Part.Nac. : " & DevuelveCampo("Select Dbo.TG_Encuentra_Descripcion_Ubigeo('" & RTrim(Rs!Cod_UbigeoM) & "')", cCONNECT)
  Plin strCadena

  strCadena = "   " & "*Nivel Educativo : " & Rs!DescripcionNEducativo
  Plin strCadena

  strCadena = "   " & "*Modalidad de Contrato : " & Rs!Des_Modalidad
  Plin strCadena


  strCadena = "   " & "*Email : " & Rs!Email
  Plin strCadena

  Plin "   " & "------------------------------------------------------------------------------------------------------"
  

  If Txtcod_Fabrica.Text = "002" Then
    strCadena = "   " & "*ESSALUD Vida : " & Rs!Flg_ESSALUD_Vida & "   " & "*Sindicalizado : " & Rs!Flg_Sindicalizado & "   " & "*Discapacitado : " & Rs!Flg_Discapacitado
    Plin strCadena
    Plin "   " & "______________________________________________________________________________________________________"
  End If
  
  
  Plin "   " & " "
  Plin "   " & " "
  strCadena = "   " & "                                                                  ____________________                 _______________"
  Plin strCadena
  strCadena = "   " & "                                                                  Firma del Trabajador                 Huella Digital"
  Plin strCadena
  strCadena = "   " & "                                                                  " & Rs!Tipo_Documento & ": " & Rs!nro_docide
  Plin strCadena
    
    
 End With
  
  Close #1
  
oPrint.SendPrint "c:\workarea\FichaTrabajador.txt"
Set oPrint = Nothing

'Unload Me
Exit Sub
Resume
ErrorHandler:
    Close #1
    ErrorHandler err, "Impresion Factura"
End Sub

Sub Lineas(Cantidad As Integer)
Dim I As Integer
For I = 0 To Cantidad
  Plin "     "
Next I
End Sub
Sub ReporteDH()
On Error GoTo ErrorImpresion
Dim oo As Object, sRuta As String

Dim porcesar As String
porcesar = "N"
If Me.chkporcesar.Value = 1 Then
porcesar = "S"
End If

    
    If MsgBox("¿Imprimir utilizando Microsoft Excel?", vbQuestion + vbYesNo, "Impresion Derecho Habientes") = vbYes Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open App.Path & "\RptDerechoHabientes.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        strSQL = "rh_Muestra_DerechoHabientesImpresion '" & sOpcion & "','" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Txt_Centro & "','" & vusu & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & IIf(Chk_Cesados, "S", "N") & "','" & IIf(chkFiltrarRTPS, "N", "S") & "','" & porcesar & "' "
        oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipo)
        
    Else
        sRuta = vRuta & "\RptDerechoHabientes.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = sRuta
        oo.OfficeDocumentSheet = Replace(sRuta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        strSQL = "rh_Muestra_DerechoHabientesImpresion '" & sOpcion & "','" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Txt_Centro & "','" & vusu & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & IIf(Chk_Cesados, "S", "N") & "','" & IIf(chkFiltrarRTPS, "N", "S") & "' ,'" & porcesar & "'"
        oo.Run strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipo)
        
    End If
    Set oo = Nothing
Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Sub GrabarM()
Dim sRows As Integer
Dim SMES As String
Dim SANO As String
On Error GoTo hand


    
        strSQL = "EXEC Rh_UpActualiza_OperarioNombres  '" & _
        GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & _
        Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & _
        Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & _
        Trim(Me.txt_ApTrabajador) & "','" & _
        Trim(Me.txt_AmTrabajador) & "','" & _
        Trim(Me.txtReloj) & "','" & _
        Trim(Me.txt_NoTrabajador) & "'," & _
        IIf(IsNull(Me.dtpFecIngreso.Value), "NULL", "'" & Me.dtpFecIngreso.Value & "'") & _
        "," & IIf(IsNull(Me.dtpFecCese.Value), "NULL", "'" & Me.dtpFecCese.Value & "'") & _
        "," & IIf(IsNull(Me.Dtcontrato.Value), "NULL", "'" & Me.Dtcontrato.Value & "'") & _
        ",'" & Trim(txtCod_MotivoCese.Text) & "'"
            
Call ExecuteSQL(cCONNECT, strSQL)

          
Exit Sub
hand:
    ErrorHandler err, "DesaBilita Empleado"
End Sub

Private Sub ImprimirTrabajadoresSinWRAP()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    strSQL = "EXEC RH_MUESTRA_TRABAJADORES_SIN_CHARLA_WRAP"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptTrabajadoresSinWRAP.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
'********************
Private Sub Txt_Codcargo_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    Call BuscaCargo(1)
 End If
End Sub

Private Sub Txt_Cargo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCargo (2)
End If
End Sub

Public Sub BuscaCargo(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset


    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION where cod_Ocupacion like '%" & Trim(Txt_Codcargo.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' order by Codigo"
        'oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION"
        Else
        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION where Des_Ocupacion like '%" & Trim(Txt_Cargo.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' order by Descripcion"
    End If
    
    oTipo.Caption = "Buscar Cargo"
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(codigo) <> "" Then
        Txt_Codcargo.Text = codigo
        Txt_Cargo.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtCodEstablecimiento.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub
Private Sub TxtCodEstablecimiento_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then

    Call BuscaEstablecimiento(1)
   
End If
End Sub
Private Sub TxtEstablecimiento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaEstablecimiento 2
End If
End Sub


Public Sub BuscaEstablecimiento(Tipo As String)


    Dim oTipo As New frmBusqGeneral3
    Dim Rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Establecimiento as Codigo, Des_Establecimiento as Descripcion from rh_establecimientos where  cod_fabrica='" & Txtcod_Fabrica.Text & "' and Cod_Establecimiento like '%" & Trim(txtCodEstablecimiento.Text) & "%' order by Cod_Establecimiento"
        
    Else
        oTipo.sQuery = "select Cod_Establecimiento as Codigo, Des_Establecimiento as Descripcion from rh_establecimientos where cod_fabrica='" & Txtcod_Fabrica.Text & "' and Des_Establecimiento like '%" & Trim(Txt_Descosto.Text) & "%' order by Cod_Establecimiento"
    
    End If
    
    oTipo.Caption = "Buscar Establecimiento"
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(codigo) <> "" Then
        txtCodEstablecimiento.Text = codigo
        txtEstablecimiento.Text = Descripcion
        
        codigo = "": Descripcion = ""
        'vCod_costo = DevuelveCampo("select Cod_CenCost from Rh_Centros_Costos where Cod_CenCost ='" & Trim(Txt_centro.Text) & "' order by Cod_CenCost", cCONNECT)
        fnbCambioPropuesto.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub Txt_Centro2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto2 1
    If Txt_Centro2.Text = "" Then
        BuscaCosto2 2
    End If
End If
End Sub

Private Sub Txt_Descosto2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto2 2
End If
End Sub

Public Sub BuscaCosto2(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro2 = Trim(Txt_Centro2)
    Txt_Descosto2 = Trim(Txt_Descosto2)
    
    'strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "'"
      strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro2 & "','" & Txt_Descosto2 & "','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "'"

    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 1000
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Centro2 = Trim(rstAux!cod_Cencost)
            Txt_Centro2.Tag = Trim(rstAux!cod_Cencost)
            Txt_Descosto2 = Trim(rstAux!Descripcion)
            Txt_Codcargo.SetFocus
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



Private Sub txtCod_MotivoCese_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BUSCAMOTIVOCESE 1
End If

End Sub

Private Sub txtDes_MotivoCese_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BUSCAMOTIVOCESE 2
End If
End Sub


Private Sub BUSCAMOTIVOCESE(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Cod_Motivo_Cese, Descripcion  from Rh_Motivos_Cese_Personal where"
    txtCod_MotivoCese = Trim(txtCod_MotivoCese)
    txtDes_MotivoCese = Trim(txtDes_MotivoCese)
    sField = txtCod_MotivoCese
    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_Motivo_Cese like  '%" & Trim(txtCod_MotivoCese.Text) & "%' order by Descripcion"
    Case 2: strSQL = strSQL & " Descripcion like '%" & Trim(txtDes_MotivoCese.Text) & "%' order by Descripcion"
    End Select
    
    txtCod_MotivoCese = ""
    txtDes_MotivoCese = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_MotivoCese = rstAux!Cod_Motivo_Cese
            txtDes_MotivoCese = rstAux!Descripcion
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                txtCod_MotivoCese.Enabled = False
                txtDes_MotivoCese.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Function Validar_MotivoCese() As Boolean
    Dim blSW As Boolean
    
        blSW = True
If (IIf(IsNull(Me.dtpFecCese.Value), "NULL", "'" & Me.dtpFecCese.Value & "'")) <> "NULL" Then
   
   If Trim(txtCod_MotivoCese) = Empty Then
        blSW = False
    End If

    If Trim(txtDes_MotivoCese) = Empty Then
        blSW = False
    End If
End If

    Validar_MotivoCese = blSW
End Function

Sub ExportarXLS()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim oo As Object
        
    strSQL = "EXEC RH_TRABAJADORES_GENERA_EXCEL"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la exportación", vbExclamation
        Exit Sub
    End If

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Contactos.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", oRs
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub PorAfiliarAFP()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim oo As Object
        
    strSQL = "EXEC RH_TRABAJADORES_POR_AFILIAR_AFP"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la exportación", vbExclamation
        Exit Sub
    End If

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\TrabajadoresPorAfiliarAFP.xltm"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", oRs
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub FichaPDF()

On Error GoTo errx
Dim Resultado As Variant
Dim I As Integer, Max As Double, Num_Sel As Integer, sError As Boolean
Dim strSQL As String
Dim msgTitulo As String
Dim VLman_arch As String

'******Si no existe la carpeta la creamos

If Dir("c:\Fichas_PDF", vbDirectory) = vbNullString Then
MkDir ("c:\Fichas_PDF")
End If

'********NUMERO DE ARCHIVOS
    Dim Fichero As String
    Dim numF As Integer
    numF = 0
    Fichero = Dir("c:\Fichas_PDF\*.pdf")
    Do While Fichero <> ""
      numF = numF + 1
      Fichero = Dir
    Loop

'******Limpiamos la carpeta
If numF > 0 Then

Kill ("c:\Fichas_PDF\*.pdf")

End If

Call ImprimirPdf

Exit Sub

errx:
    MsgBox err.Description, vbCritical, msgTitulo
    Screen.MousePointer = vbDefault
End Sub

Private Sub ImprimirPdf()
On Error GoTo err:
    Dim oo As Object
    Dim xCodBarras As String
    Dim Scod_Fabrica As String, STipoTrab As String, SCodigoTrab As String
    Dim sRuta_Logo As String
    
    sRuta_Logo = DevuelveCampo("SELECT RUTA_LOGO = ISNULL(RUTA_LOGO,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    
    If GridEX1.RowCount = 0 Then Exit Sub
    
    Scod_Fabrica = Trim(GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index))
    STipoTrab = Mid(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 1, 1)
    SCodigoTrab = Mid(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 3, 5)
    
    sdesfabrica = Trim(DevuelveCampo("select des_fabrica from tg_empresa where cod_fabrica = '" & Scod_Fabrica & "'", cCONNECT))
    sruc = Trim(DevuelveCampo("select num_ruc from tg_empresa where cod_fabrica = '" & Scod_Fabrica & "'", cCONNECT))
    sdetallefabrica = Trim(DevuelveCampo("select descripcion_area from tg_empresa where cod_fabrica = '" & Scod_Fabrica & "'", cCONNECT))
    
    strSQL = "RH_Imprimir_Ficha_Trabajador '" & Scod_Fabrica & "','" & STipoTrab & "','" & SCodigoTrab & "','" & vusu & "'"
       
    Set Rs_PDF = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If Rs_PDF.RecordCount > 0 Then
    
        Set oo = CreateObject("excel.application")
        oo.Visible = False
        oo.Workbooks.Open vRuta & "\RptFichaTrabajador.xlt"
        oo.DisplayAlerts = False
        oo.Run "Reporte", Rs_PDF, sdesfabrica, sruc, sdetallefabrica, sRuta_Logo, cCONNECT
    
        Set oo = Nothing
    
    Else
        Call MsgBox("No hay datos para mostrar", vbInformation, "Mensaje")
    End If
  
Exit Sub
err:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
