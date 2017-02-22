VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_Amonestaciones_Suspenciones 
   Caption         =   "Amonestaciones y Suspensiones"
   ClientHeight    =   9825
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   16275
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   9825
   ScaleWidth      =   16275
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkTodos 
      Caption         =   "Seleccionar Todos"
      Height          =   195
      Left            =   330
      TabIndex        =   114
      Top             =   2760
      Width           =   1695
   End
   Begin VB.Frame FrmGuardarDatos 
      Caption         =   "INGRESAR DATOS DE SUSPENDIDO - AMONESTADO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9705
      Left            =   4425
      TabIndex        =   33
      Top             =   15
      Visible         =   0   'False
      Width           =   8265
      Begin VB.TextBox txtCod_Amonestacion 
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         Height          =   285
         Left            =   4170
         TabIndex        =   106
         Top             =   2520
         Width           =   2925
      End
      Begin VB.CommandButton CmdSalir 
         Caption         =   "&Salir"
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
         Left            =   7200
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   49
         Top             =   4740
         Width           =   975
      End
      Begin VB.CommandButton CmdGuardar 
         Caption         =   "&Grabar"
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
         Left            =   7200
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":0D62
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   3900
         Width           =   975
      End
      Begin VB.Frame Frame7 
         Caption         =   "Amonestación / Suspensión"
         Height          =   6705
         Left            =   120
         TabIndex        =   44
         Top             =   2940
         Width           =   6975
         Begin VB.TextBox txtInformeReferencia 
            Height          =   315
            Left            =   1290
            TabIndex        =   111
            Top             =   6120
            Width           =   5565
         End
         Begin VB.TextBox txtDesTipoFalta 
            Height          =   285
            Left            =   2040
            TabIndex        =   109
            Top             =   4500
            Width           =   4815
         End
         Begin VB.TextBox txtCodTipoFalta 
            Height          =   285
            Left            =   1290
            LinkItem        =   "txtCodTipoFalta"
            TabIndex        =   108
            Top             =   4500
            Width           =   735
         End
         Begin VB.TextBox txtCodArticulo4 
            Height          =   285
            Left            =   870
            MaxLength       =   3
            TabIndex        =   103
            Top             =   2454
            Width           =   735
         End
         Begin VB.TextBox txtDescArticulo4 
            Height          =   285
            Left            =   1620
            TabIndex        =   102
            Top             =   2454
            Width           =   5265
         End
         Begin VB.TextBox txtInciso4 
            Height          =   285
            Left            =   870
            Locked          =   -1  'True
            TabIndex        =   101
            Top             =   2766
            Width           =   6015
         End
         Begin VB.TextBox txtCodArticulo3 
            Height          =   285
            Left            =   870
            MaxLength       =   3
            TabIndex        =   98
            Top             =   1830
            Width           =   735
         End
         Begin VB.TextBox txtDescArticulo3 
            Height          =   285
            Left            =   1620
            TabIndex        =   97
            Top             =   1830
            Width           =   5265
         End
         Begin VB.TextBox txtInciso3 
            Height          =   285
            Left            =   870
            Locked          =   -1  'True
            TabIndex        =   96
            Top             =   2142
            Width           =   6015
         End
         Begin VB.TextBox txtCodArticulo2 
            Height          =   285
            Left            =   870
            MaxLength       =   3
            TabIndex        =   93
            Top             =   1206
            Width           =   735
         End
         Begin VB.TextBox txtDescArticulo2 
            Height          =   285
            Left            =   1620
            TabIndex        =   92
            Top             =   1206
            Width           =   5265
         End
         Begin VB.TextBox txtInciso2 
            Height          =   285
            Left            =   870
            Locked          =   -1  'True
            TabIndex        =   91
            Top             =   1518
            Width           =   6015
         End
         Begin VB.TextBox txtNomSolicita 
            Height          =   285
            Left            =   1620
            TabIndex        =   80
            Top             =   3390
            Width           =   5265
         End
         Begin VB.TextBox txtCodSolicita 
            Height          =   285
            Left            =   870
            TabIndex        =   79
            Top             =   3390
            Width           =   735
         End
         Begin VB.TextBox txtCodigo 
            Height          =   285
            Left            =   870
            TabIndex        =   72
            Top             =   3078
            Width           =   735
         End
         Begin VB.TextBox txtNombre 
            Height          =   285
            Left            =   1620
            TabIndex        =   71
            Top             =   3078
            Width           =   5265
         End
         Begin VB.TextBox TxtConsecuencia 
            Height          =   525
            Left            =   1290
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   69
            Top             =   5490
            Width           =   5565
         End
         Begin VB.TextBox txtInciso 
            Height          =   285
            Left            =   870
            Locked          =   -1  'True
            TabIndex        =   7
            Top             =   894
            Width           =   6015
         End
         Begin VB.TextBox txtDescArticulo 
            Height          =   285
            Left            =   1620
            TabIndex        =   46
            Top             =   582
            Width           =   5265
         End
         Begin VB.TextBox txtCodArticulo 
            Height          =   285
            Left            =   870
            MaxLength       =   3
            TabIndex        =   6
            Top             =   582
            Width           =   735
         End
         Begin VB.Frame FrmRegistroFechas 
            Height          =   675
            Left            =   120
            TabIndex        =   59
            Top             =   3750
            Visible         =   0   'False
            Width           =   6735
            Begin MSComCtl2.DTPicker RegFechaInicio 
               Height          =   285
               Left            =   3000
               TabIndex        =   60
               Top             =   240
               Width           =   1485
               _ExtentX        =   2619
               _ExtentY        =   503
               _Version        =   393216
               CustomFormat    =   "MMM yyyy"
               Format          =   162201601
               CurrentDate     =   37887
            End
            Begin MSComCtl2.DTPicker RegFechaFin 
               Height          =   285
               Left            =   5160
               TabIndex        =   61
               Top             =   240
               Width           =   1365
               _ExtentX        =   2408
               _ExtentY        =   503
               _Version        =   393216
               CustomFormat    =   "MMM yyyy"
               Format          =   162201601
               CurrentDate     =   37887
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "Registro Fechas:"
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
               Left            =   120
               TabIndex        =   64
               Top             =   285
               Width           =   1455
            End
            Begin VB.Image Image2 
               Height          =   525
               Left            =   1680
               Picture         =   "Frm_Amonestaciones_Suspenciones.frx":1D40
               Top             =   120
               Width           =   540
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "Fin:"
               Height          =   195
               Left            =   4800
               TabIndex        =   63
               Top             =   285
               Width           =   255
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               Caption         =   "Inicio:"
               Height          =   195
               Left            =   2400
               TabIndex        =   62
               Top             =   285
               Width           =   420
            End
         End
         Begin VB.TextBox TxtObservacion 
            Height          =   525
            Left            =   1290
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   8
            Top             =   4920
            Width           =   5565
         End
         Begin VB.TextBox TxtCodAmonestacion 
            Height          =   285
            Left            =   870
            MaxLength       =   3
            TabIndex        =   5
            Top             =   270
            Width           =   735
         End
         Begin VB.TextBox TxtDesAmonestacion 
            Height          =   285
            Left            =   1620
            TabIndex        =   45
            Top             =   270
            Width           =   5265
         End
         Begin VB.Label Label35 
            Caption         =   "Referencia del Informe:"
            Height          =   435
            Left            =   120
            TabIndex        =   112
            Top             =   6075
            Width           =   1050
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Falta:"
            Height          =   195
            Left            =   120
            TabIndex        =   110
            Top             =   4545
            Width           =   975
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            Caption         =   "Artículo 4:"
            Height          =   195
            Left            =   90
            TabIndex        =   105
            Top             =   2499
            Width           =   735
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            Caption         =   "Inciso 4:"
            Height          =   195
            Left            =   90
            TabIndex        =   104
            Top             =   2811
            Width           =   600
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            Caption         =   "Artículo 3:"
            Height          =   195
            Left            =   90
            TabIndex        =   100
            Top             =   1875
            Width           =   735
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            Caption         =   "Inciso 3:"
            Height          =   195
            Left            =   90
            TabIndex        =   99
            Top             =   2187
            Width           =   600
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Artículo 2:"
            Height          =   195
            Left            =   90
            TabIndex        =   95
            Top             =   1251
            Width           =   735
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            Caption         =   "Inciso 2:"
            Height          =   195
            Left            =   90
            TabIndex        =   94
            Top             =   1563
            Width           =   600
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Solicita:"
            Height          =   195
            Left            =   90
            TabIndex        =   81
            Top             =   3435
            Width           =   555
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            Caption         =   "Autoriza:"
            Height          =   195
            Left            =   90
            TabIndex        =   73
            Top             =   3123
            Width           =   615
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            Caption         =   "Consecuencia:"
            Height          =   195
            Left            =   120
            TabIndex        =   70
            Top             =   5490
            Width           =   1065
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "Inciso:"
            Height          =   195
            Left            =   90
            TabIndex        =   68
            Top             =   939
            Width           =   465
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "Artículo:"
            Height          =   195
            Left            =   90
            TabIndex        =   67
            Top             =   627
            Width           =   600
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Tipo:"
            Height          =   195
            Left            =   90
            TabIndex        =   66
            Top             =   315
            Width           =   360
         End
         Begin VB.Line Line2 
            BorderWidth     =   2
            X1              =   120
            X2              =   6840
            Y1              =   3740
            Y2              =   3740
         End
         Begin VB.Label Label13 
            Caption         =   "Descripción Falta:"
            Height          =   405
            Left            =   120
            TabIndex        =   50
            Top             =   4920
            Width           =   915
         End
      End
      Begin VB.Frame Frame5 
         Height          =   510
         Left            =   120
         TabIndex        =   42
         Top             =   2370
         Width           =   2655
         Begin MSComCtl2.DTPicker FechaReg 
            Height          =   285
            Left            =   960
            TabIndex        =   4
            Top             =   160
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   162201601
            CurrentDate     =   37887
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Fecha:"
            Height          =   195
            Left            =   150
            TabIndex        =   43
            Top             =   205
            Width           =   495
         End
      End
      Begin VB.Frame FrmTrabajador 
         Enabled         =   0   'False
         Height          =   2190
         Left            =   120
         TabIndex        =   34
         Top             =   180
         Width           =   6975
         Begin VB.TextBox Txt_DesCencosto 
            Height          =   285
            Left            =   1890
            Locked          =   -1  'True
            TabIndex        =   89
            Top             =   1144
            Width           =   4935
         End
         Begin VB.TextBox Txt_CenCost 
            Height          =   285
            Left            =   1140
            Locked          =   -1  'True
            ScrollBars      =   1  'Horizontal
            TabIndex        =   88
            Top             =   1144
            Width           =   735
         End
         Begin VB.TextBox TxtDesSede 
            Height          =   285
            Left            =   1890
            Locked          =   -1  'True
            TabIndex        =   85
            Top             =   1472
            Width           =   4935
         End
         Begin VB.TextBox TxtCodSede 
            Height          =   285
            Left            =   1140
            Locked          =   -1  'True
            ScrollBars      =   1  'Horizontal
            TabIndex        =   84
            Top             =   1472
            Width           =   735
         End
         Begin VB.TextBox TxtCodCargo 
            Height          =   285
            Left            =   1140
            Locked          =   -1  'True
            MaxLength       =   4
            TabIndex        =   83
            Top             =   1800
            Width           =   735
         End
         Begin VB.TextBox TxtDesCargo 
            Height          =   285
            Left            =   1890
            Locked          =   -1  'True
            TabIndex        =   82
            Top             =   1800
            Width           =   4935
         End
         Begin VB.TextBox Txt_Des_ing 
            Height          =   285
            Left            =   1890
            TabIndex        =   38
            Top             =   488
            Width           =   4935
         End
         Begin VB.TextBox Txt_planilla_ing 
            Height          =   285
            Left            =   1140
            ScrollBars      =   1  'Horizontal
            TabIndex        =   2
            Top             =   488
            Width           =   735
         End
         Begin VB.TextBox Txt_Fabrica_Ingreso 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1140
            MaxLength       =   3
            TabIndex        =   37
            Top             =   160
            Width           =   735
         End
         Begin VB.TextBox Txt_Des_fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1890
            TabIndex        =   36
            Top             =   160
            Width           =   4935
         End
         Begin VB.TextBox Txt_tipo_ingreso 
            Height          =   285
            Left            =   1140
            MaxLength       =   4
            TabIndex        =   3
            Top             =   816
            Width           =   735
         End
         Begin VB.TextBox Txt_des_tipo_ing 
            Height          =   285
            Left            =   1890
            TabIndex        =   35
            Top             =   816
            Width           =   4935
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            Caption         =   "Centro Costo:"
            Height          =   195
            Left            =   120
            TabIndex        =   90
            Top             =   1189
            Width           =   960
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Sede:"
            Height          =   195
            Left            =   120
            TabIndex        =   87
            Top             =   1517
            Width           =   420
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Cargo:"
            Height          =   195
            Left            =   120
            TabIndex        =   86
            Top             =   1845
            Width           =   465
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla:"
            Height          =   195
            Left            =   120
            TabIndex        =   41
            Top             =   533
            Width           =   900
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   150
            TabIndex        =   40
            Top             =   205
            Width           =   570
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   120
            TabIndex        =   39
            Top             =   861
            Width           =   810
         End
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         Caption         =   "Código:"
         Height          =   195
         Left            =   3390
         TabIndex        =   107
         Top             =   2580
         Width           =   540
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos de Búsqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   2685
      Left            =   165
      TabIndex        =   0
      Top             =   30
      Width           =   15945
      Begin VB.CommandButton cmdGenerar 
         Caption         =   "&Generar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   14790
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":2C46
         Style           =   1  'Graphical
         TabIndex        =   115
         Top             =   360
         Width           =   975
      End
      Begin VB.CommandButton cmdCambiaEstado 
         Caption         =   "&Cambia Estado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   14790
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":3C24
         Style           =   1  'Graphical
         TabIndex        =   113
         Top             =   1440
         Width           =   975
      End
      Begin VB.CommandButton cmdImprime 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   13710
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":44EE
         Style           =   1  'Graphical
         TabIndex        =   77
         Top             =   1440
         Width           =   975
      End
      Begin VB.CommandButton CmdArticulos 
         Caption         =   "&Artículos Incisos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   13710
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":4DB8
         Style           =   1  'Graphical
         TabIndex        =   65
         Top             =   360
         Width           =   975
      End
      Begin VB.Frame FrmRangoFechas 
         Height          =   2445
         Left            =   3090
         TabIndex        =   53
         Top             =   120
         Visible         =   0   'False
         Width           =   7275
         Begin VB.TextBox txtCod_Area 
            Height          =   285
            Left            =   1080
            TabIndex        =   75
            Top             =   2040
            Width           =   720
         End
         Begin VB.TextBox txtNombre_Area 
            Height          =   285
            Left            =   1905
            TabIndex        =   74
            Top             =   2040
            Width           =   3315
         End
         Begin MSComCtl2.DTPicker DtpInicial 
            Height          =   285
            Left            =   1080
            TabIndex        =   54
            Top             =   210
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   162201601
            CurrentDate     =   37887
         End
         Begin MSComCtl2.DTPicker DtpFinal 
            Height          =   285
            Left            =   3780
            TabIndex        =   55
            Top             =   210
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   162201601
            CurrentDate     =   37887
         End
         Begin GridEX20.GridEX GridEX2 
            Height          =   1455
            Left            =   1080
            TabIndex        =   78
            Top             =   570
            Width           =   4155
            _ExtentX        =   7329
            _ExtentY        =   2566
            Version         =   "2.0"
            AutomaticSort   =   -1  'True
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            BackColorBkg    =   -2147483624
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "Frm_Amonestaciones_Suspenciones.frx":5682
            FormatStyle(2)  =   "Frm_Amonestaciones_Suspenciones.frx":57BA
            FormatStyle(3)  =   "Frm_Amonestaciones_Suspenciones.frx":586A
            FormatStyle(4)  =   "Frm_Amonestaciones_Suspenciones.frx":591E
            FormatStyle(5)  =   "Frm_Amonestaciones_Suspenciones.frx":59F6
            FormatStyle(6)  =   "Frm_Amonestaciones_Suspenciones.frx":5AAE
            FormatStyle(7)  =   "Frm_Amonestaciones_Suspenciones.frx":5B8E
            ImageCount      =   0
            PrinterProperties=   "Frm_Amonestaciones_Suspenciones.frx":5BAE
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            Caption         =   "Area:"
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
            TabIndex        =   76
            Top             =   2070
            Width           =   465
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Planta:"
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
            TabIndex        =   58
            Top             =   690
            Width           =   615
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Fin:"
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
            Left            =   3180
            TabIndex        =   57
            Top             =   270
            Width           =   330
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Inicio:"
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
            TabIndex        =   56
            Top             =   270
            Width           =   540
         End
      End
      Begin VB.OptionButton OptRango 
         Caption         =   "Rango de Fechas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   480
         TabIndex        =   52
         Top             =   1890
         Width           =   2415
      End
      Begin VB.CommandButton Cmd_Eliminar 
         Caption         =   "&Eliminar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   12630
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":5D86
         Style           =   1  'Graphical
         TabIndex        =   51
         Top             =   1440
         Width           =   975
      End
      Begin VB.CommandButton CmdNuevoRegistro 
         Caption         =   "&Nuevo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   10470
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":6B10
         Style           =   1  'Graphical
         TabIndex        =   48
         Top             =   1440
         Width           =   975
      End
      Begin VB.CommandButton CmdMotivos 
         Caption         =   "&Motivos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   12630
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":79AA
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   360
         Width           =   975
      End
      Begin VB.CommandButton Cmd_Detalle 
         Caption         =   "&Modificar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   11550
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":8844
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   1440
         Width           =   975
      End
      Begin VB.OptionButton Opt_Trabajador_Mes 
         Caption         =   "Trabajador/ Mes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   480
         TabIndex        =   30
         Top             =   1440
         Width           =   1815
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   11550
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":A0DE
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   360
         Width           =   975
      End
      Begin VB.Frame Fra_Fecha 
         Height          =   615
         Left            =   7800
         TabIndex        =   16
         Top             =   480
         Visible         =   0   'False
         Width           =   2415
         Begin MSComCtl2.DTPicker Dtp_Fecha 
            Height          =   285
            Left            =   840
            TabIndex        =   17
            Top             =   240
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   162201601
            CurrentDate     =   37887
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Fecha:"
            Height          =   195
            Left            =   240
            TabIndex        =   18
            Top             =   360
            Width           =   495
         End
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   555
         Left            =   7800
         TabIndex        =   13
         Top             =   480
         Visible         =   0   'False
         Width           =   2415
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   840
            TabIndex        =   14
            Top             =   200
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   162201603
            CurrentDate     =   37887
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes"
            Height          =   195
            Left            =   120
            TabIndex        =   15
            Top             =   240
            Width           =   630
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1560
         Left            =   3090
         TabIndex        =   19
         Top             =   360
         Width           =   7245
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2070
            TabIndex        =   28
            Top             =   960
            Width           =   4905
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1320
            MaxLength       =   4
            TabIndex        =   27
            Top             =   960
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   2070
            TabIndex        =   22
            Top             =   240
            Width           =   2295
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   1320
            MaxLength       =   3
            TabIndex        =   21
            Top             =   240
            Width           =   735
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   1320
            ScrollBars      =   1  'Horizontal
            TabIndex        =   1
            Top             =   600
            Width           =   735
         End
         Begin VB.TextBox Txt_Planilla 
            Height          =   285
            Left            =   2070
            TabIndex        =   20
            Top             =   600
            Width           =   2295
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador"
            Height          =   195
            Left            =   90
            TabIndex        =   29
            Top             =   1050
            Width           =   765
         End
         Begin VB.Line Line1 
            BorderWidth     =   2
            X1              =   4500
            X2              =   4500
            Y1              =   240
            Y2              =   840
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   90
            TabIndex        =   24
            Top             =   285
            Width           =   570
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Trabajador"
            Height          =   195
            Left            =   90
            TabIndex        =   23
            Top             =   645
            Width           =   1125
         End
      End
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   10470
         Picture         =   "Frm_Amonestaciones_Suspenciones.frx":BB90
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   360
         Width           =   975
      End
      Begin VB.OptionButton Opt_Mes 
         Caption         =   "Mes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   480
         TabIndex        =   11
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton Opt_Dia 
         Caption         =   "Dia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   480
         TabIndex        =   10
         Top             =   750
         Width           =   975
      End
      Begin VB.OptionButton Opt_Trabajador_Dia 
         Caption         =   "Trabajador/ Dia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   480
         TabIndex        =   9
         Top             =   960
         Width           =   1935
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6735
      Left            =   165
      TabIndex        =   25
      Top             =   3000
      Width           =   15945
      _ExtentX        =   28125
      _ExtentY        =   11880
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Amonestaciones_Suspenciones.frx":CB6E
      Column(2)       =   "Frm_Amonestaciones_Suspenciones.frx":CC36
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Amonestaciones_Suspenciones.frx":CCDA
      FormatStyle(2)  =   "Frm_Amonestaciones_Suspenciones.frx":CE12
      FormatStyle(3)  =   "Frm_Amonestaciones_Suspenciones.frx":CEC2
      FormatStyle(4)  =   "Frm_Amonestaciones_Suspenciones.frx":CF76
      FormatStyle(5)  =   "Frm_Amonestaciones_Suspenciones.frx":D04E
      FormatStyle(6)  =   "Frm_Amonestaciones_Suspenciones.frx":D106
      ImageCount      =   0
      PrinterProperties=   "Frm_Amonestaciones_Suspenciones.frx":D1E6
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   7890
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Amonestaciones_Suspenciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String, Tipo As String
Dim SQL As String
Public Codigo As String
Public Descripcion As String, TipoAdd As String
Public sCodigo As String, sDescripcion As String, sTipoAdd As String
Dim SANO As String, smensual As String
Dim SMES As String, ssecuencia As Integer
Dim sSedes As String

Sub mostrar()

On Error GoTo Fin

If Opt_Mes.Value = True Then
    Tipo = "1"
    
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    
    strSQL = " EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '" & Trim(Tipo) & "','" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_Tipo.Text) & "','','" & Format(Dtp_Fecha, "dd/mm/yyyy") & "', '" & SANO & "','" & SMES & "'"
End If

If Opt_Dia.Value = True Then
    Tipo = "2"
    
    strSQL = " EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '" & Trim(Tipo) & "','" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_Tipo.Text) & "','','" & Format(Dtp_Fecha, "dd/mm/yyyy") & "', '" & SANO & "','" & SMES & "'"
End If
   
If Opt_Trabajador_Dia.Value = True Then
    Tipo = "3"
    
    strSQL = " EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '" & Trim(Tipo) & "','" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_Tipo.Text) & "','" & Trim(TxtCod_Trabajador.Text) & "','" & Format(Dtp_Fecha, "dd/mm/yyyy") & "', '" & SANO & "','" & SMES & "'"
End If
   
If Opt_Trabajador_Mes.Value = True Then
    Tipo = "4"
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    
    strSQL = " EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '" & Trim(Tipo) & "','" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_Tipo.Text) & "','" & Trim(TxtCod_Trabajador.Text) & "','" & Format(Dtp_Fecha, "dd/mm/yyyy") & "', '" & SANO & "','" & SMES & "'"
End If


If OptRango.Value = True Then
    Tipo = "5"
    Total_Seleccionados
    
    strSQL = " EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '" & Trim(Tipo) & "','" & Trim(Txtcod_Fabrica.Text) & "','','','','" & Format(DtpInicial, "dd/mm/yyyy") & "','','','','','','','','" & Format(DtpInicial, "dd/mm/yyyy") & "','" & Format(DtpFinal, "dd/mm/yyyy") & "','','',0,'','','','','','" & Trim(txtCod_Area.Text) & "','" & Trim(sSedes) & "'"

End If

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

Formato_Grilla
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Formato_Grilla()
     With GridEX1.Columns("Sel")
      .TextAlignment = jgexAlignCenter
      .ColumnType = jgexCheckBox
      .EditType = jgexEditCheckBox
      .Width = 500
    End With
    GridEX1.Columns("Cod_Fabrica").Visible = False
    GridEX1.Columns("Tip_Trabajador").Width = 350
    GridEX1.Columns("Cod_Trabajador").Width = 600
    GridEX1.Columns("Nombre").Width = 3600
    GridEX1.Columns("mes").Width = 600
    GridEX1.Columns("ano").Width = 600
    GridEX1.Columns("Secuencia").Width = 300
    GridEX1.Columns("Descripcion_Amonestacion_Suspencion").Width = 1500
    GridEX1.Columns("Centro_Costo").Width = 3600
'    GridEX1.Columns("Des_Establecimiento").Width = 1500
    GridEX1.Columns("Cod_Ocupacion").Width = 500
    GridEX1.Columns("Des_Ocupacion").Width = 2500
    GridEX1.Columns("Observacion").Width = 3500
    
    GridEX1.Columns("Tipo_Amonestacion_Suspencion").Visible = False
    GridEX1.Columns("Des_Planilla").Visible = False
    GridEX1.Columns("Des_Establecimiento").Visible = False
    GridEX1.Columns("COD_ESTABLECIMIENTO").Visible = False
    GridEX1.Columns("COD_PLANTA").Visible = False
    GridEX1.Columns("RH_Cod_Area_Grupo").Visible = False
    
    GridEX1.Columns("tip_trabajador").Caption = "Tipo"
    GridEX1.Columns("cod_trabajador").Caption = "Código"
    GridEX1.Columns("Descripcion_Amonestacion_Suspencion").Caption = "Descripción"
    GridEX1.Columns("mes").Caption = "Mes"
    GridEX1.Columns("ano").Caption = "Año"
    GridEX1.Columns("cod_cencost").Caption = "Cod. Centro Costo"
    GridEX1.Columns("des_planta").Caption = "Planta"
    GridEX1.Columns("des_ocupacion").Caption = "Ocupación"
    GridEX1.Columns("fecha_Registro").Caption = "Fecha registro"
    
    GridEX1.Columns("Cod_Amonestacion_Suspencion").Caption = "Código"
    GridEX1.Columns("Informe_Referencia").Caption = "Inf. Referencia"
    GridEX1.Columns("Cod_TipoFalta").Caption = "Tipo Falta"
    GridEX1.Columns("Des_TipoFalta").Visible = False
End Sub

Private Sub Cmd_Detalle_Click()
If GridEX1.RowCount = 0 Then Exit Sub

    Tipo = "U"
     
    ssecuencia = GridEX1.Value(GridEX1.Columns("Secuencia").Index)
     
    Txt_Fabrica_Ingreso.Text = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
    Txt_planilla_ing.Text = GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)
    Txt_Des_ing.Text = GridEX1.Value(GridEX1.Columns("Des_Planilla").Index)
    Txt_tipo_ingreso.Text = GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)
    Txt_des_tipo_ing.Text = GridEX1.Value(GridEX1.Columns("Nombre").Index)
    Txt_CenCost.Text = GridEX1.Value(GridEX1.Columns("COD_CENCOST").Index)
    Txt_DesCencosto.Text = GridEX1.Value(GridEX1.Columns("Centro_Costo").Index)
    TxtCodSede.Text = GridEX1.Value(GridEX1.Columns("COD_ESTABLECIMIENTO").Index)
    TxtDesSede.Text = GridEX1.Value(GridEX1.Columns("Des_Establecimiento").Index)
    TxtCodCargo.Text = GridEX1.Value(GridEX1.Columns("COD_OCUPACION").Index)
    TxtDesCargo.Text = GridEX1.Value(GridEX1.Columns("Des_Ocupacion").Index)
    FechaReg = GridEX1.Value(GridEX1.Columns("FECHA_REGISTRO").Index)
    TxtCodAmonestacion.Text = GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index)
    TxtDesAmonestacion.Text = GridEX1.Value(GridEX1.Columns("Descripcion_Amonestacion_Suspencion").Index)
    TxtObservacion.Text = GridEX1.Value(GridEX1.Columns("OBSERVACION").Index)
    txtCodArticulo.Text = GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO").Index)
    txtDescArticulo.Text = GridEX1.Value(GridEX1.Columns("ARTICULO").Index)
    txtInciso.Text = GridEX1.Value(GridEX1.Columns("INCISO").Index)
    txtCodArticulo2.Text = GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO2").Index)
    txtDescArticulo2.Text = GridEX1.Value(GridEX1.Columns("ARTICULO2").Index)
    txtInciso2.Text = GridEX1.Value(GridEX1.Columns("INCISO2").Index)
    txtCodArticulo3.Text = GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO3").Index)
    txtDescArticulo3.Text = GridEX1.Value(GridEX1.Columns("ARTICULO3").Index)
    txtInciso3.Text = GridEX1.Value(GridEX1.Columns("INCISO3").Index)
    txtCodArticulo4.Text = GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO4").Index)
    txtDescArticulo4.Text = GridEX1.Value(GridEX1.Columns("ARTICULO4").Index)
    txtInciso4.Text = GridEX1.Value(GridEX1.Columns("INCISO4").Index)
    TxtConsecuencia.Text = GridEX1.Value(GridEX1.Columns("CONSECUENCIA").Index)
    txtCodigo.Text = GridEX1.Value(GridEX1.Columns("COD_PERSONA_AUTORIZA").Index)
    txtNombre.Text = GridEX1.Value(GridEX1.Columns("PERSONA_AUTORIZA").Index)
    txtCodSolicita.Text = GridEX1.Value(GridEX1.Columns("COD_PERSONA_SOLICITA").Index)
    txtNomSolicita.Text = GridEX1.Value(GridEX1.Columns("PERSONA_SOLICITA").Index)
    
    txtCod_Amonestacion.Text = GridEX1.Value(GridEX1.Columns("Cod_Amonestacion_Suspencion").Index)
    txtInformeReferencia.Text = GridEX1.Value(GridEX1.Columns("Informe_Referencia").Index)
    txtCodTipoFalta.Text = GridEX1.Value(GridEX1.Columns("Cod_TipoFalta").Index)
    txtDesTipoFalta.Text = GridEX1.Value(GridEX1.Columns("Des_TipoFalta").Index)
    
    If GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index) = "2" Or GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index) = "4" Then
            FrmRegistroFechas.Visible = True
            If IsNull(GridEX1.Value(GridEX1.Columns("FECHA_INICIAL").Index)) Then
                RegFechaInicio = Format(Now, "dd/mm/yyyy")
            Else
                 RegFechaInicio = GridEX1.Value(GridEX1.Columns("FECHA_INICIAL").Index)
            End If
            
            If IsNull(GridEX1.Value(GridEX1.Columns("FECHA_FINAL").Index)) Then
                RegFechaFin = Format(Now, "dd/mm/yyyy")
            Else
                RegFechaFin = GridEX1.Value(GridEX1.Columns("FECHA_FINAL").Index)
            End If
    Else
            FrmRegistroFechas.Visible = False
    End If
    
    FrmGuardarDatos.Visible = True
    
    FrmTrabajador.Enabled = False
    CmdBuscar.Enabled = False
    CmdImprimir.Enabled = False
    CmdMotivos.Enabled = False
    CmdNuevoRegistro.Enabled = False
    Cmd_Eliminar.Enabled = False
    CmdArticulos.Enabled = False
    
    GridEX1.Enabled = False
    
End Sub

Private Sub Cmd_Eliminar_Click()
On Error GoTo hand

  If GridEX1.RowCount = 0 Then Exit Sub
  If MsgBox("Esta Seguro de Eliminar el Registro...?", vbQuestion + vbYesNo, "Eliminar Registro") = vbNo Then Exit Sub
  
  Tipo = "D"
  
    strSQL = " EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '" & Trim(Tipo) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("FECHA_REGISTRO").Index)) & "', '" & Trim(GridEX1.Value(GridEX1.Columns("ANO").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("mes").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Secuencia").Index)) & "', " & Trim(GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index)) & ""
    
    Call ExecuteSQL(cCONNECT, strSQL)
  
  Tipo = "1"
  mostrar
  
Exit Sub
hand:
    
    ErrorHandler err, "Error al Eliminar Datos"
  
End Sub

Private Sub CmdArticulos_Click()
    Frm_Mantenimiento_Articulo_Amonestacion.Show 1
End Sub

Private Sub cmdBuscar_Click()
mostrar
End Sub

Private Sub cmdCambiaEstado_Click()
On Error GoTo hand
    Dim i As Integer, NroReg As Integer

    If GridEX1.RowCount = 0 Then Exit Sub
    If MsgBox("Esta Seguro de Cambiar el Estado...?", vbQuestion + vbYesNo, "Cambiar Estado") = vbNo Then Exit Sub
    
    Tipo = "C"

    NroReg = GridEX1.RowCount
    GridEX1.MoveFirst

    For i = 1 To NroReg
        If GridEX1.Value(GridEX1.Columns("SEL").Index) Then
            strSQL = " EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '" & Trim(Tipo) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("FECHA_REGISTRO").Index)) & "', '" & Trim(GridEX1.Value(GridEX1.Columns("ANO").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("mes").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Secuencia").Index)) & "', " & Trim(GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index)) & ""
            Call ExecuteSQL(cCONNECT, strSQL)
        End If
        GridEX1.MoveNext
    Next i

    Tipo = "1"
    mostrar
  
Exit Sub
hand:
    
    ErrorHandler err, "Error al Eliminar Datos"
  
End Sub

Private Sub cmdGenerar_Click()
    
    Frm_Amonestacion_Suspencion_Genera.Show 1

End Sub

Private Sub cmdGuardar_Click()
On Error GoTo hand

    strSQL = " EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '" & Trim(Tipo) & "','" & Trim(Txt_Fabrica_Ingreso.Text) & "','" & Trim(Txt_planilla_ing.Text) & "','" & Trim(Txt_tipo_ingreso.Text) & "','" & Format(FechaReg, "dd/mm/yyyy") & "', '" & Format(FechaReg, "yyyy") & "','" & Format(FechaReg, "mm") & "','" & ssecuencia & "','" & TxtCodAmonestacion.Text & "','" & Trim(Txt_CenCost.Text) & "','" & Trim(TxtCodSede.Text) & "','" & Trim(TxtCodCargo.Text) & "','" & Trim(TxtObservacion.Text) & "',NULL,NULL,'" & Trim(Format(RegFechaInicio, "dd/mm/yyyy")) & "','" & Trim(Format(RegFechaFin, "dd/mm/yyyy")) & "','" & Trim(txtCodArticulo.Text) & "','" & Trim(TxtConsecuencia.Text) & "','" & Trim(txtCodigo.Text) & "','" & Trim(txtNombre.Text) & "','" & Trim(txtCodSolicita.Text) & "','" & Trim(txtNomSolicita.Text) & "','','','" & Trim(txtCodArticulo2.Text) & "','" & Trim(txtCodArticulo3.Text) & "','" & Trim(txtCodArticulo4.Text) & "','" & Trim(txtInformeReferencia.Text) & "','" & Trim(txtCodTipoFalta.Text) & "'"
    
    Call ExecuteSQL(cCONNECT, strSQL)
    
    FrmGuardarDatos.Visible = False
    
    Txt_Tipo.Text = Trim(Txt_planilla_ing.Text)
    
    mostrar

    CmdBuscar.Enabled = True
    CmdImprimir.Enabled = True
    CmdMotivos.Enabled = True
    CmdNuevoRegistro.Enabled = True
    Cmd_Detalle.Enabled = True
    GridEX1.Enabled = True
    Cmd_Eliminar.Enabled = True
    CmdArticulos.Enabled = True

Exit Sub
hand:

       MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    
'    ErrorHandler err, "Error de Registro Datos"
 ' CmdBuscar.Enabled = True
'    CmdImprimir.Enabled = True
'    CmdMotivos.Enabled = True
'    CmdNuevoRegistro.Enabled = True
'    Cmd_Detalle.Enabled = True
'    GridEX1.Enabled = True
'    Cmd_Eliminar.Enabled = True
    
End Sub

Private Sub cmdImprime_Click()
'    On Error GoTo hand
'    Dim oo As Object
'    Dim Ruta As String
'    Dim sCargoAutoriza As String, sCodArticulo As String, sArticulo As String, sCodInciso As String, sDesInciso As String
'    Dim sCodArticulo2 As String, sCodInciso2 As String, sDesInciso2 As String
'    Dim sCodArticulo3 As String, sCodInciso3 As String, sDesInciso3 As String
'    Dim sCodArticulo4 As String, sCodInciso4 As String, sDesInciso4 As String
'    Dim sFecha As String, sFechas As String, sObservacion As String, sGlosa As String, dFechaInicio As String, dFechaFin As String
'    Dim RutaLogo As String
'
'    If GridEX1.RowCount = 0 Then Exit Sub
'
'    strSQL = "SELECT RutaFoto = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
'    RutaLogo = DevuelveCampo(strSQL, cCONNECT)
'
'    sCargoAutoriza = DevuelveCampo("SELECT B.DES_OCUPACION FROM TG_OPERARIO A INNER JOIN AS_OCUPACION B ON A.COD_FABRICA = B.COD_FABRICA AND A.COD_OCUPACION = B.COD_OCUPACION WHERE A.Tip_Trabajador + A.Cod_Trabajador = '" & Trim(GridEX1.Value(GridEX1.Columns("COD_PERSONA_AUTORIZA").Index)) & "'", cCONNECT)
'    sFecha = Format(CDate(GridEX1.Value(GridEX1.Columns("FECHA_REGISTRO").Index)), "DD") & " de " & Format(CDate(GridEX1.Value(GridEX1.Columns("FECHA_REGISTRO").Index)), "MMMM") & " del " & Format(CDate(GridEX1.Value(GridEX1.Columns("FECHA_REGISTRO").Index)), "YYYY")
'
'    sCodArticulo = Trim(GridEX1.Value(GridEX1.Columns("ARTICULO").Index))
'    sCodInciso = DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO").Index)) & "'", cCONNECT)
'    sDesInciso = DevuelveCampo("SELECT Descripcion_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO").Index)) & "'", cCONNECT)
'    sCodArticulo2 = Trim(GridEX1.Value(GridEX1.Columns("ARTICULO2").Index))
'    sCodInciso2 = DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO2").Index)) & "'", cCONNECT)
'    sDesInciso2 = DevuelveCampo("SELECT Descripcion_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO2").Index)) & "'", cCONNECT)
'    sCodArticulo3 = Trim(GridEX1.Value(GridEX1.Columns("ARTICULO3").Index))
'    sCodInciso3 = DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO3").Index)) & "'", cCONNECT)
'    sDesInciso3 = DevuelveCampo("SELECT Descripcion_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO3").Index)) & "'", cCONNECT)
'    sCodArticulo4 = Trim(GridEX1.Value(GridEX1.Columns("ARTICULO4").Index))
'    sCodInciso4 = DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO4").Index)) & "'", cCONNECT)
'    sDesInciso4 = DevuelveCampo("SELECT Descripcion_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO4").Index)) & "'", cCONNECT)
'
'    sArticulo = "Que, usted ha incurrido en falta a sus obligaciones de trabajo y procedimientos establecidos de la empresa; de conformidad con el Artículo " & sCodArticulo & " Inciso " & Trim(sCodInciso) & " " & Chr(34) & Trim(sDesInciso) & Chr(34)
'
'    If Trim(sCodArticulo2) <> "" Then
'        sArticulo = sArticulo & ", Artículo " & sCodArticulo2 & " Inciso " & Trim(sCodInciso2) & " " & Chr(34) & Trim(sDesInciso2) & Chr(34)
'    End If
'    If Trim(sCodArticulo3) <> "" Then
'        sArticulo = sArticulo & ", Artículo " & sCodArticulo3 & " Inciso " & Trim(sCodInciso3) & " " & Chr(34) & Trim(sDesInciso3) & Chr(34)
'    End If
'    If Trim(sCodArticulo4) <> "" Then
'        sArticulo = sArticulo & ", Artículo " & sCodArticulo4 & " Inciso " & Trim(sCodInciso4) & " " & Chr(34) & Trim(sDesInciso4) & Chr(34)
'    End If
'
'    sObservacion = GridEX1.Value(GridEX1.Columns("OBSERVACION").Index) & " " & GridEX1.Value(GridEX1.Columns("CONSECUENCIA").Index)
'
'    If GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index) = 1 Then
'        If Trim(sCodArticulo) = "62" And Trim(sCodInciso) = "13" Then
'            Ruta = App.Path & "\AMONESTACIONEFI.xlt"
'        Else
'            Ruta = App.Path & "\AMONESTACION.xlt"
'        End If
'    Else
'        Ruta = App.Path & "\SUSPENSION.xlt"
'
'        dFechaInicio = GridEX1.Value(GridEX1.Columns("FECHA_INICIAL").Index)
'        dFechaFin = GridEX1.Value(GridEX1.Columns("FECHA_FINAL").Index)
'
'        If dFechaInicio = dFechaFin Then
'            sFechas = "el día " & CStr(dFechaInicio)
'        Else
'            sFechas = "desde el día " & CStr(dFechaInicio) & " hasta el día " & CStr(dFechaFin)
'        End If
'
'        sGlosa = "En tal sentido y habiéndose analizado su lamentable proceder, consideramos que en esta oportunidad se ha decidido imponerle una sanción disciplinaria consistente en Suspensión, por haber cometido una FALTA GRAVE el cual será efectivo " & sFechas & ", el documento será incorporado a su file personal."
'    End If
'
'    Screen.MousePointer = 11
'    Set oo = CreateObject("excel.application")
'    oo.Workbooks.Open Ruta
'    oo.Visible = True
'    oo.DisplayAlerts = False
'    oo.Run "reporte", GridEX1.Value(GridEX1.Columns("PERSONA_AUTORIZA").Index), sCargoAutoriza, GridEX1.Value(GridEX1.Columns("Nombre").Index), GridEX1.Value(GridEX1.Columns("Des_Ocupacion").Index), sFecha, sArticulo, sObservacion, sGlosa, RutaLogo
'    Set oo = Nothing
'    Screen.MousePointer = 0
'Exit Sub
'hand:
'    Screen.MousePointer = 0
'    ErrorHandler err, "Reporte"
'    Set oo = Nothing

'If GridEX1.RowCount = 0 Then Exit Sub
'
'Call GenerarDocumentosWord


On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim sCodArticulo As String
Dim sCodInciso As String
Dim RutaLogo As String
Dim Rs As New ADODB.Recordset

    strSQL = "SELECT RutaFoto = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    RutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    sCodArticulo = Trim(GridEX1.Value(GridEX1.Columns("ARTICULO").Index))
    sCodInciso = DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("CODIGO_ARTICULO").Index)) & "'", cCONNECT)

    strSQL = "EXEC RRHH_MANTENIMIENTO_AMONESTACION_SUSPENSION  '3','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Fecha_Registro").Index) & "','',''," & GridEX1.Value(GridEX1.Columns("secuencia").Index) & ""
    
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index) = 1 Then
        If Trim(sCodArticulo) = "62" And Trim(sCodInciso) = "13" Then
            Ruta = vRuta & "\RptAmonestacionEfi.xlt"
        Else
            Ruta = vRuta & "\RptAmonestacion.xlt"
        End If
    End If
    
    If GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index) = 2 Then
        Ruta = vRuta & "\RptSuspension.xlt"
    End If

    If GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index) = 3 Then
        Ruta = vRuta & "\RptAmonestacion_NuevoFormato.xlt"
    End If
    
    If GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index) = 4 Then
        Ruta = vRuta & "\RptSuspension_NuevoFormato.xlt"
    End If
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Rs, RutaLogo, cCONNECT
    Set oo = Nothing
Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing

End Sub

'Sub GenerarDocumentosWord()
'    Dim vRango As String, vOpcion As String
'    Dim gWordAplicacion As Object
'    On Error GoTo ErrorImpresion
'    Dim oo As Object
'    Dim oWord As Application
'    Dim oDoc As Document
'    Dim Fecha_Conformidad As String
'    Dim sRutaPlantilla As String
'    Dim sNomArchivo As String
'    Dim sTrabajador As String, sDni As String, sArticulo As String, sCargo As String
'    Dim sObservacion As String, sInciso As String, sDescInciso As String, sConsecuencia As String
'    Dim sArticulo2 As String, sInciso2 As String, sDescInciso2 As String
'    Dim sArticulo3 As String, sInciso3 As String, sDescInciso3 As String
'    Dim sArticulo4 As String, sInciso4 As String, sDescInciso4 As String
'    Dim sFechas As String, sPersonaAutoriza As String, sCargoAutoriza As String
'    Dim dFechaInicio As Date, dFechaFin As Date
'    Dim sNombreArchivo As String
'
'    sTrabajador = Trim(GridEX1.Value(GridEX1.Columns("Nombre").Index)) 'oRs.Fields("Nombre").Value
'    sArticulo = Trim(GridEX1.Value(GridEX1.Columns("Articulo").Index)) 'Trim(oRs.Fields("Articulo").Value)
'    sInciso = Trim(DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("Codigo_Articulo").Index)) & "'", cCONNECT)) 'Trim(oRs.Fields("NumInciso").Value)
'    sDescInciso = " " & Chr(34) & Trim(DevuelveCampo("SELECT Descripcion_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("Codigo_Articulo").Index)) & "'", cCONNECT)) & Chr(34) 'Trim(oRs.Fields("Inciso").Value)
'
'    sArticulo2 = Trim(GridEX1.Value(GridEX1.Columns("Articulo2").Index)) 'Trim(oRs.Fields("Articulo").Value)
'    sInciso2 = Trim(DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("Codigo_Articulo2").Index)) & "'", cCONNECT)) 'Trim(oRs.Fields("NumInciso").Value)
'    sDescInciso2 = " " & Chr(34) & Trim(DevuelveCampo("SELECT Descripcion_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("Codigo_Articulo2").Index)) & "'", cCONNECT)) & Chr(34) 'Trim(oRs.Fields("Inciso").Value)
'    sArticulo3 = Trim(GridEX1.Value(GridEX1.Columns("Articulo3").Index)) 'Trim(oRs.Fields("Articulo").Value)
'    sInciso3 = Trim(DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("Codigo_Articulo3").Index)) & "'", cCONNECT)) 'Trim(oRs.Fields("NumInciso").Value)
'    sDescInciso3 = " " & Chr(34) & Trim(DevuelveCampo("SELECT Descripcion_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("Codigo_Articulo3").Index)) & "'", cCONNECT)) & Chr(34) 'Trim(oRs.Fields("Inciso").Value)
'    sArticulo4 = Trim(GridEX1.Value(GridEX1.Columns("Articulo4").Index)) 'Trim(oRs.Fields("Articulo").Value)
'    sInciso4 = Trim(DevuelveCampo("SELECT Numero_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("Codigo_Articulo4").Index)) & "'", cCONNECT)) 'Trim(oRs.Fields("NumInciso").Value)
'    sDescInciso4 = " " & Chr(34) & Trim(DevuelveCampo("SELECT Descripcion_Inciso_Amonestacion FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(GridEX1.Value(GridEX1.Columns("Codigo_Articulo4").Index)) & "'", cCONNECT)) & Chr(34) 'Trim(oRs.Fields("Inciso").Value)
'
'    sCargo = Trim(GridEX1.Value(GridEX1.Columns("Des_Ocupacion").Index)) ' Trim(oRs.Fields("Cargo").Value)
'    sObservacion = Trim(GridEX1.Value(GridEX1.Columns("Observacion").Index)) 'Trim(oRs.Fields("Observacion").Value)
'    sConsecuencia = Trim(GridEX1.Value(GridEX1.Columns("Consecuencia").Index))  'Trim(oRs.Fields("Consecuencia").Value)
'    sPersonaAutoriza = Trim(GridEX1.Value(GridEX1.Columns("Persona_Autoriza").Index)) 'Trim(oRs.Fields("Persona_Autoriza").Value)
'    sCargoAutoriza = DevuelveCampo("SELECT B.DES_OCUPACION FROM TG_OPERARIO A INNER JOIN AS_OCUPACION B ON A.COD_FABRICA = B.COD_FABRICA AND A.COD_OCUPACION = B.COD_OCUPACION WHERE A.Tip_Trabajador + A.Cod_Trabajador = '" & Trim(GridEX1.Value(GridEX1.Columns("Cod_Persona_Autoriza").Index)) & "'", cCONNECT) 'Trim(oRs.Fields("Cod_Persona_Autoriza").Value)
'
'    If GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion_Suspencion").Index) = 1 Then 'oRs.Fields("Tipo").Value
'        If sArticulo = "62" And sInciso = "13" Then
'            sNomArchivo = "AMONESTACIONEFI"
'        Else
'            sNomArchivo = "AMONESTACION"
'        End If
'        sNombreArchivo = "AMONESTACION-" & Trim(GridEX1.Value(GridEX1.Columns("Nombre").Index)) 'oRs.Fields("Nombre").Value
'    Else
'        sNomArchivo = "SUSPENSION"
'        sNombreArchivo = "SUSPENSION-" & Trim(GridEX1.Value(GridEX1.Columns("Nombre").Index)) 'oRs.Fields("Nombre").Value
'    End If
'
'    sRutaPlantilla = vRuta & "\" & vemp & sNomArchivo & ".DOT"
'
'    Set oWord = New Application
'    Set oDoc = oWord.Documents.Add(sRutaPlantilla, False, 0, True) 'Original
'    Set gWordAplicacion = oDoc.Application
'    Set oDoc = oWord.Documents.Add(sRutaPlantilla, False, 0, True) 'Copia
'    Set gWordAplicacion = oDoc.Application
'    Set oDoc = oWord.Documents.Add(, False, 0, True) 'Lista
'    Set gWordAplicacion = oDoc.Application
'    gWordAplicacion.Visible = True
'
'    gWordAplicacion.Documents(3).Select
'    gWordAplicacion.Selection.WholeStory
'    gWordAplicacion.Selection.Copy
'    gWordAplicacion.Documents(2).Select
'    gWordAplicacion.Selection.PasteAndFormat (wdPasteDefault)
'
'    Call ReemplazarValores(gWordAplicacion, "@TRABAJADOR", Trim(sTrabajador))
'
'    If sArticulo4 <> "" Then
'        Call ReemplazarValores(gWordAplicacion, "@ARTICULO4", ", " & Trim(sArticulo4))
'        Call ReemplazarValores(gWordAplicacion, "@INCISO4", "  " & Trim(sInciso4))
'        Call ReemplazarValores(gWordAplicacion, "@DESCINCISO4", " " & Trim(sDescInciso4))
'    Else
'        Call ReemplazarValores(gWordAplicacion, "@ARTICULO4", "")
'        Call ReemplazarValores(gWordAplicacion, "@INCISO4", "")
'        Call ReemplazarValores(gWordAplicacion, "@DESCINCISO4", "")
'    End If
'
'    If sArticulo3 <> "" Then
'        Call ReemplazarValores(gWordAplicacion, "@ARTICULO3", ", " & Trim(sArticulo3))
'        Call ReemplazarValores(gWordAplicacion, "@INCISO3", "  " & Trim(sInciso3))
'        Call ReemplazarValores(gWordAplicacion, "@DESCINCISO3", " " & Trim(sDescInciso3))
'    Else
'        Call ReemplazarValores(gWordAplicacion, "@ARTICULO3", "")
'        Call ReemplazarValores(gWordAplicacion, "@INCISO3", "")
'        Call ReemplazarValores(gWordAplicacion, "@DESCINCISO3", "")
'    End If
'
'    If sArticulo2 <> "" Then
'        Call ReemplazarValores(gWordAplicacion, "@ARTICULO2", ", " & Trim(sArticulo2))
'        Call ReemplazarValores(gWordAplicacion, "@INCISO2", "  " & Trim(sInciso2))
'        Call ReemplazarValores(gWordAplicacion, "@DESCINCISO2", " " & Trim(sDescInciso2))
'    Else
'        Call ReemplazarValores(gWordAplicacion, "@ARTICULO2", "")
'        Call ReemplazarValores(gWordAplicacion, "@INCISO2", "")
'        Call ReemplazarValores(gWordAplicacion, "@DESCINCISO2", "")
'    End If
'
'    Call ReemplazarValores(gWordAplicacion, "@ARTICULO ", Trim(sArticulo))
'    Call ReemplazarValores(gWordAplicacion, "@INCISO ", Trim(sInciso))
'    Call ReemplazarValores(gWordAplicacion, "@DESCINCISO ", sDescInciso)
'    Call ReemplazarValores(gWordAplicacion, "@CARGO", Trim(sCargo))
'    Call ReemplazarValores(gWordAplicacion, "@OBSERVACION", Trim(sObservacion))
'    Call ReemplazarValores(gWordAplicacion, "@CONSECUENCIA", Trim(sConsecuencia))
'    Call ReemplazarValores(gWordAplicacion, "@AUTORIZA", Trim(sPersonaAutoriza))
'    Call ReemplazarValores(gWordAplicacion, "@OCUPACION", Trim(sCargoAutoriza))
'
'    If oRs.Fields("Tipo").Value = 2 Then
'        dFechaInicio = oRs.Fields("Fecha_Inicial").Value
'        dFechaFin = oRs.Fields("Fecha_Final").Value
'        If dFechaInicio = dFechaFin Then
'            sFechas = "el día " & CStr(dFechaInicio)
'        Else
'            sFechas = "desde el día " & CStr(dFechaInicio) & " hasta el día " & CStr(dFechaFin)
'        End If
'
'        Call ReemplazarValores(gWordAplicacion, "@FECHAINICIO", sFechas)
'    End If
'
'    Fecha_Conformidad = Format(CDate(oRs.Fields("Fecha_Registro").Value), "DD") & " de " & Format(CDate(oRs.Fields("Fecha_Registro").Value), "MMMM") & " del " & Format(CDate(oRs.Fields("Fecha_Registro").Value), "YYYY")
'    Call ReemplazarValores(gWordAplicacion, "@dia_ini", Fecha_Conformidad)
'
'    gWordAplicacion.Selection.WholeStory
'    gWordAplicacion.Selection.Copy
'    gWordAplicacion.Documents(1).Select
'    gWordAplicacion.Selection.EndKey
'    gWordAplicacion.Selection.PasteAndFormat (wdPasteDefault)
'
'    Clipboard.Clear
'    gWordAplicacion.Documents(3).Close False
'    gWordAplicacion.Documents(2).Close False
'
'    oDoc.SaveAs FileName:=sNombreArchivo, LockComments:=False, Password:="", AddToRecentFiles:= _
'                        False, WritePassword:="", ReadOnlyRecommended:=False, EmbedTrueTypeFonts:= _
'                        False, SaveNativePictureFormat:=False, SaveFormsData:=False, _
'                        SaveAsAOCELetter:=False
'
'    If gWordAplicacion.Visible = False Then gWordAplicacion.Visible = True
'    Call gWordAplicacion.Activate
'
'    Set gWordAplicacion = Nothing
'
'    Exit Sub
'ErrorImpresion:
'    Set oo = Nothing
'    ErrorHandler err, "Reporte"
'End Sub
'
'
'Private Sub cmdimprimir_Click()
'    On Error GoTo hand
'    Dim oo As Object
'    Dim Ruta As String
'
'    If GridEX1.RowCount = 0 Then Exit Sub
'
'    Ruta = App.Path & "\Rpt_Listado_Amonestaciones_Suspensiones.xlt"
'    Screen.MousePointer = 11
'    Set oo = CreateObject("excel.application")
'    oo.Workbooks.Open Ruta
'    oo.Visible = True
'    oo.DisplayAlerts = False
'    oo.Run "reporte", Me.GridEX1.ADORecordset, vemp
'    Set oo = Nothing
'    Screen.MousePointer = 0
'Exit Sub
'hand:
'    Screen.MousePointer = 0
'    ErrorHandler err, "Reporte"
'    Set oo = Nothing
'End Sub

Private Sub CmdImprimir_Click()
    On Error GoTo hand
    Dim oo As Object
    Dim Ruta As String

    If GridEX1.RowCount = 0 Then Exit Sub
    
    Ruta = App.Path & "\Rpt_Listado_Amonestaciones_Suspensiones.xlt"
    Screen.MousePointer = 11
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Me.GridEX1.ADORecordset, vemp
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "Reporte"
    Set oo = Nothing
End Sub

Private Sub CmdMotivos_Click()
Frm_Mantenimiento_Amonestaciones.Show 1
End Sub

Private Sub CmdNuevoRegistro_Click()
    Tipo = "I"
    ssecuencia = 0
    FrmGuardarDatos.Visible = True
    Limpiar_Texto

    Txt_Fabrica_Ingreso.Text = Trim(Txtcod_Fabrica)
    Txt_Des_fabrica.Text = Trim(TxtNom_Fabrica)
    FrmTrabajador.Enabled = True
    
    CmdBuscar.Enabled = False
    CmdImprimir.Enabled = False
    CmdMotivos.Enabled = False
    Cmd_Detalle.Enabled = False
    GridEX1.Enabled = False
    Cmd_Eliminar.Enabled = False
    FrmTrabajador.Enabled = True
    FrmRegistroFechas.Visible = False
    CmdArticulos.Enabled = False
    Txt_planilla_ing.SetFocus
End Sub

Sub Limpiar_Texto()
    Txt_planilla_ing.Text = ""
    Txt_Des_ing.Text = ""
    Txt_tipo_ingreso.Text = ""
    Txt_des_tipo_ing.Text = ""
    Txt_CenCost.Text = ""
    Txt_DesCencosto.Text = ""
    TxtCodSede.Text = ""
    TxtDesSede.Text = ""
    TxtCodCargo.Text = ""
    TxtDesCargo.Text = ""
    FechaReg = Date
    TxtCodAmonestacion.Text = ""
    TxtDesAmonestacion.Text = ""
    TxtObservacion.Text = ""
    txtCodArticulo.Text = ""
    txtDescArticulo.Text = ""
    txtInciso.Text = ""
    txtCodArticulo2.Text = ""
    txtDescArticulo2.Text = ""
    txtInciso2.Text = ""
    txtCodArticulo3.Text = ""
    txtDescArticulo3.Text = ""
    txtInciso3.Text = ""
    txtCodArticulo4.Text = ""
    txtDescArticulo4.Text = ""
    txtInciso4.Text = ""
    TxtConsecuencia.Text = ""
    txtCodigo.Text = ""
    txtNombre.Text = ""
    txtCodSolicita.Text = ""
    txtNomSolicita.Text = ""
End Sub

Private Sub cmdSalir_Click()
FrmGuardarDatos.Visible = False
Limpiar_Texto

    CmdBuscar.Enabled = True
    CmdImprimir.Enabled = True
    CmdMotivos.Enabled = True
    CmdNuevoRegistro.Enabled = True
    Cmd_Detalle.Enabled = True
    GridEX1.Enabled = True
    Cmd_Eliminar.Enabled = True
    CmdArticulos.Enabled = True
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Form_Load()
    dtpAnoMes = Now
    Dtp_Fecha = Now
    RegFechaInicio = Now
    RegFechaFin = Now
    Opt_Mes.Value = True
    Fra_Anomes.Visible = True
       Frame2.Height = 930
        BuscaFabrica 1
        Txt_Tipo = "P"
        mostrar
        Txt_Tipo = ""
        
        CmdBuscar.Enabled = True
    CmdImprimir.Enabled = True
    CmdMotivos.Enabled = True
    CmdNuevoRegistro.Enabled = True
    Cmd_Detalle.Enabled = True
    GridEX1.Enabled = True
    Cmd_Eliminar.Enabled = True
    FrmTrabajador.Enabled = True
    CmdArticulos.Enabled = True
'    Txtcod_Fabrica.SetFocus
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Select Case ColIndex
        Case Is = GridEX1.Columns("SEL").Index
            Cancel = False
        Case Else
            Cancel = True
    End Select
End Sub

Private Sub Opt_Dia_Click()
    Limpiar
    Habilitar
    Fra_Anomes.Visible = False
    Fra_Fecha.Visible = True
    FrmRangoFechas.Visible = False
    Txtcod_Fabrica.SetFocus
    Frame2.Height = 930
   
     BuscaFabrica 1
     
End Sub

Private Sub Opt_Mes_Click()
    Limpiar
    Habilitar
    Fra_Anomes.Visible = True
    Fra_Fecha.Visible = False
    FrmRangoFechas.Visible = False
    
    Txtcod_Fabrica.SetFocus
    
    
    Frame2.Height = 930
     BuscaFabrica 1
    
     
    
End Sub

Sub Limpiar()
Me.Txtcod_Fabrica.Text = ""
Me.TxtNom_Fabrica.Text = ""
Me.Txt_Tipo.Text = ""
Me.Txt_Planilla.Text = ""
Me.TxtCod_Trabajador.Text = ""
Me.TxtNom_Trabajador.Text = ""
dtpAnoMes = Now
Dtp_Fecha = Now
DtpInicial = Now
DtpFinal = Now
Descartar
End Sub

Sub Habilitar()
    Txtcod_Fabrica.Enabled = True
    TxtNom_Fabrica.Enabled = True
End Sub


Private Sub Opt_Trabajador_Dia_Click()
Limpiar
Frame2.Height = 1290
Fra_Anomes.Visible = False
Fra_Fecha.Visible = True
FrmRangoFechas.Visible = False
Me.Txtcod_Fabrica.Enabled = True
Me.TxtNom_Fabrica.Enabled = True

 BuscaFabrica 1

End Sub
Private Sub Opt_Trabajador_Mes_Click()
Limpiar
Frame2.Height = 1290
Fra_Anomes.Visible = True
Fra_Fecha.Visible = False
FrmRangoFechas.Visible = False
Me.Txtcod_Fabrica.Enabled = True
Me.TxtNom_Fabrica.Enabled = True

 BuscaFabrica 1
End Sub





Private Sub OptRango_Click()
Limpiar
FrmRangoFechas.Visible = True
Fra_Anomes.Visible = False
Fra_Fecha.Visible = False
BuscaFabrica 1
Sedes_Grilla
End Sub

Private Sub RegFechaFin_LostFocus()
    Call MostrarMotivoNew
End Sub

Private Sub RegFechaInicio_LostFocus()
    Call MostrarMotivoNew
End Sub

Private Sub Txt_Des_ing_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Des_ing.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADORING(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADORING(1)

            
        End If

        Txt_tipo_ingreso.SetFocus
        Limpiar_Reingresos

    End If
End Sub

Private Sub Txt_des_tipo_ing_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
        If Txt_des_tipo_ing.Text = "" Then
            Call BUSCATRABAJADOR_ING(1)
        Else
            Call BUSCATRABAJADOR_ING(3)
        End If
        
        Me.FechaReg.SetFocus
    End If
    
End Sub





Private Sub Txt_planilla_ing_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_planilla_ing.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADORING(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADORING(1)

            
        End If

        Txt_tipo_ingreso.SetFocus
        Limpiar_Reingresos

    End If
    
    
    
End Sub


Sub Limpiar_Reingresos()
Txt_tipo_ingreso.Text = ""
Txt_des_tipo_ing.Text = ""
Txt_CenCost.Text = ""
Txt_DesCencosto.Text = ""
TxtCodSede.Text = ""
TxtDesSede.Text = ""
TxtCodCargo.Text = ""
TxtDesCargo.Text = ""
FechaReg = Date
TxtCodAmonestacion.Text = ""
TxtDesAmonestacion.Text = ""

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



Private Sub Txt_tipo_ingreso_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Txt_tipo_ingreso = "" Then
      Call BUSCATRABAJADOR_ING(1)
    Else
        Call BUSCATRABAJADOR_ING(2)
    End If
    Me.FechaReg.SetFocus
End If
End Sub

Sub BUSCATRABAJADOR_ING(Tipo As Integer)
Dim oTipo As New FrmBusqGeneral4
Dim Rs As New ADODB.Recordset

Dim rstAuxi As ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & Txt_planilla_ing.Text & "' and cod_FABRICA = '" & Txt_Fabrica_Ingreso & "' AND FEC_CESE IS NULL"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & Txt_planilla_ing.Text & "%' and Cod_Trabajador = '" & Txt_tipo_ingreso.Text & "' and cod_FABRICA = '" & Txt_Fabrica_Ingreso & "' AND FEC_CESE IS NULL "
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & Txt_planilla_ing.Text & "' and apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(Txt_des_tipo_ing.Text) & "%' and cod_FABRICA = '" & Txt_Fabrica_Ingreso & "' AND FEC_CESE IS NULL"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000


oTipo.cmdCancelar.Visible = False
'CmdCancelar

oTipo.Show vbModal

If oTipo.gexLista.RowCount >= 1 Then
    oTipo.Show vbModal
'Else
''    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
'    sDescripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
'    sTipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)

End If

If Trim(sCodigo) <> "" Then
    Txt_tipo_ingreso.Text = sDescripcion
    Txt_des_tipo_ing.Text = sTipoAdd
'    TxtNom_Trabajador.Text = TipoAdd
    
    sCodigo = "": sDescripcion = "": TipoAdd = ""
    
End If


strSQL = "EXEC RRHH_MOSTRAR_DATOS_TRABAJADORES '" & Trim(Txt_planilla_ing.Text) & "' ,'" & Trim(Txt_tipo_ingreso.Text) & "'"
Set rstAuxi = CargarRecordSetDesconectado(strSQL, cCONNECT)

If rstAuxi.RecordCount > 0 Then
    Txt_CenCost.Text = rstAuxi!cod_Cencost
    Txt_DesCencosto.Text = rstAuxi!Descripcion
    TxtCodSede.Text = rstAuxi!Cod_Establecimiento
    TxtDesSede.Text = rstAuxi!Des_Establecimiento
    TxtCodCargo.Text = rstAuxi!Cod_Ocupacion
    TxtDesCargo.Text = rstAuxi!Des_Ocupacion
    
End If


Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub




Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
            If Fra_Anomes.Visible = True Then dtpAnoMes.SetFocus
'            If Fra_Anomes.Visible = False Then txtAnhioSem.SetFocus
            
        End If
'        If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
'            Fra_Anomes.Visible = False
''            fraSemana.Visible = True
'        Else
'            Fra_Anomes.Visible = True
''            fraSemana.Visible = False
'        End If
    End If
End Sub


Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% And cod_Fabrica ='" & Txtcod_Fabrica & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    
                    
                    
'                    If Txtcod_Fabrica = "001" Then
''                        txtAnhioSem.SetFocus
'
'                    Else
'                        dtpAnoMes.SetFocus
'                    End If

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Public Sub BUSCA_TIPTRABAJADORING(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_planilla_ing.Text) & "' And cod_Fabrica ='" & Txt_Fabrica_Ingreso.Text & "'"
                    Me.Txt_Des_ing.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_ing.Text) & "% And cod_Fabrica ='" & Txt_Fabrica_Ingreso & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txt_Fabrica_Ingreso & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_planilla_ing.Text = Trim(Codigo)
                        Me.Txt_Des_ing.Text = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    
                    
                    
'                    If Txtcod_Fabrica = "001" Then
''                        txtAnhioSem.SetFocus
'
'                    Else
'                        dtpAnoMes.SetFocus
'                    End If

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub txtCod_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Area.Text) = "" Then
            Call Me.BUSCA_AREA(3)
        Else
            Call Me.BUSCA_AREA(1)
        End If
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        Txt_Tipo.SetFocus
        If Txtcod_Fabrica = "001" Then
'            Fra_Anomes.Visible = False
'            fraSemana.Visible = True
        Else
            Fra_Anomes.Visible = True
'            fraSemana.Visible = False
        End If
    End If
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
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub



Private Sub txtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If TxtCod_Trabajador.Text = "" Then
        Call BUSCATRABAJADOR(1)
    Else
        Call BUSCATRABAJADOR(2)
    End If
        
    Me.CmdBuscar.SetFocus
End If
End Sub
Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New FrmBusqGeneral4
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & Txt_Tipo.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "' AND FEC_CESE IS NULL"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador = '" & Txt_Tipo.Text & "' and Cod_Trabajador = '" & TxtCod_Trabajador.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "' AND FEC_CESE IS NULL "
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "' AND FEC_CESE IS NULL AND tip_trabajador = '" & Txt_Tipo.Text & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount >= 1 Then
    oTipo.Show vbModal
'Else
'    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
'    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
'    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(sCodigo) <> "" Then
'    txtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = sDescripcion
    TxtNom_Trabajador.Text = sTipoAdd
    
    sCodigo = "": sDescripcion = "": sTipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub




Private Sub TxtCodAmonestacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.TxtCodAmonestacion.Text) = "" Then
            Call Me.BUSCA_AMONESTACIONES(3)
        Else
            Call Me.BUSCA_AMONESTACIONES(1)
        End If
        txtCodArticulo.SetFocus
        txtCodArticulo.Text = ""
        txtDescArticulo.Text = ""
        txtInciso.Text = ""
        txtCodArticulo2.Text = ""
        txtDescArticulo2.Text = ""
        txtInciso2.Text = ""
        txtCodArticulo3.Text = ""
        txtDescArticulo3.Text = ""
        txtInciso3.Text = ""
        txtCodArticulo4.Text = ""
        txtDescArticulo4.Text = ""
        txtInciso4.Text = ""
    End If
End Sub

Public Sub BUSCA_AMONESTACIONES(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "select Descripcion_Amonestacion_Suspencion as 'Descripción' from RRHH_TIPOS_AMONESTACION_SUSPENSION where tipo_amonestacion_suspencion ='" & Trim(TxtCodAmonestacion.Text) & "' "
                    Me.TxtDesAmonestacion.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_ing.Text) & "% And cod_Fabrica ='" & Txt_Fabrica_Ingreso & "'" ' ORDER BY Descripción"
                        oTipo.sQuery = "select tipo_amonestacion_suspencion as 'Código',Descripcion_Amonestacion_Suspencion as 'Descripción' from RRHH_TIPOS_AMONESTACION_SUSPENSION WHERE Descripcion_Amonestacion_Suspencion LIKE '%" & Trim(Me.TxtDesAmonestacion.Text) & "%'"
                         
                    Else
                        oTipo.sQuery = "select tipo_amonestacion_suspencion as 'Código',Descripcion_Amonestacion_Suspencion as 'Descripción' from RRHH_TIPOS_AMONESTACION_SUSPENSION "
'                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txt_Fabrica_Ingreso & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.TxtCodAmonestacion.Text = Trim(Codigo)
                        Me.TxtDesAmonestacion.Text = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    
                    
                    
'                    If Txtcod_Fabrica = "001" Then
''                        txtAnhioSem.SetFocus
'
'                    Else
'                        dtpAnoMes.SetFocus
'                    End If

    End Select
    
    If TxtCodAmonestacion.Text = "2" Or TxtCodAmonestacion.Text = "4" Then
        FrmRegistroFechas.Visible = True
        RegFechaInicio.SetFocus
    Else
        FrmRegistroFechas.Visible = False
        Me.TxtObservacion.SetFocus
    End If
    
    
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO AMONESTACION"
End Sub

Private Sub txtCodArticulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodArticulo.Text) = "" Then
            Call Me.Busca_Articulo_Amonestacion(3)
        Else
            Call Me.Busca_Articulo_Amonestacion(1)
        End If
        Call MostrarMotivo
        Call MostrarMotivoNew
        txtCodArticulo2.SetFocus
        txtCodArticulo2.Text = ""
        txtDescArticulo2.Text = ""
        txtInciso2.Text = ""
        txtCodArticulo3.Text = ""
        txtDescArticulo3.Text = ""
        txtInciso3.Text = ""
        txtCodArticulo4.Text = ""
        txtDescArticulo4.Text = ""
        txtInciso4.Text = ""
    End If
End Sub

Private Sub txtCodArticulo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodArticulo2.Text) = "" Then
            Call Me.Busca_Articulo_Amonestacion2(3)
        Else
            Call Me.Busca_Articulo_Amonestacion2(1)
        End If
        Call MostrarMotivoNew
        txtCodArticulo3.SetFocus
        txtCodArticulo3.Text = ""
        txtDescArticulo3.Text = ""
        txtInciso3.Text = ""
        txtCodArticulo4.Text = ""
        txtDescArticulo4.Text = ""
        txtInciso4.Text = ""
    End If
End Sub

Private Sub txtCodArticulo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodArticulo3.Text) = "" Then
            Call Me.Busca_Articulo_Amonestacion3(3)
        Else
            Call Me.Busca_Articulo_Amonestacion3(1)
        End If
        Call MostrarMotivoNew
        txtCodArticulo4.SetFocus
        txtCodArticulo4.Text = ""
        txtDescArticulo4.Text = ""
        txtInciso4.Text = ""
    End If
End Sub

Private Sub txtCodArticulo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodArticulo4.Text) = "" Then
            Call Me.Busca_Articulo_Amonestacion4(3)
        Else
            Call Me.Busca_Articulo_Amonestacion4(1)
        End If
        Call MostrarMotivoNew
        txtCodigo.SetFocus
    End If
End Sub

Private Sub txtCodSolicita_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodSolicita.Text) = "" Then
            Call Me.BUSCA_TRABAJADOR(3)
        Else
            Call Me.BUSCA_TRABAJADOR(1)
        End If
    End If
End Sub

Private Sub txtCodTipoFalta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodTipoFalta.Text) = "" Then
            Call Me.BUSCA_TIPOFALTA(3)
        Else
            Call Me.BUSCA_TIPOFALTA(1)
        End If

        txtCodTipoFalta.SetFocus
    End If
End Sub

Private Sub TxtDesAmonestacion_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
        If TxtDesAmonestacion.Text = "" Then
            Call BUSCA_AMONESTACIONES(3)
        Else
            Call BUSCA_AMONESTACIONES(2)
        End If
    End If
End Sub

Private Sub txtDescArticulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtDescArticulo.Text = "" Then
            Call Me.Busca_Articulo_Amonestacion(3)
        Else
            Call Me.Busca_Articulo_Amonestacion(2)
        End If
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        Me.CmdBuscar.SetFocus
    End If
End Sub

Private Sub txtNombre_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_AREA(2)
    End If
End Sub

Private Sub txtNomSolicita_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_TRABAJADOR(2)
    End If
End Sub

Public Sub Busca_Articulo_Amonestacion(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "SELECT RTRIM(Numero_Articulo_Amonestacion) as 'Descripción' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(Me.txtCodArticulo.Text) & "'"
                Me.txtDescArticulo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral3
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Codigo_Articulo_Amonestacion as 'Código', RTRIM(Numero_Articulo_Amonestacion) AS 'Descripción', (RTRIM(Numero_Inciso_Amonestacion) +' - '+ Descripcion_Inciso_Amonestacion) AS 'Inciso' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Numero_Articulo_Amonestacion LIKE '%" & Trim(Me.txtDescArticulo.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT Codigo_Articulo_Amonestacion as 'Código', RTRIM(Numero_Articulo_Amonestacion) AS 'Descripción', (RTRIM(Numero_Inciso_Amonestacion) +' - '+ Descripcion_Inciso_Amonestacion) AS 'Inciso' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION ORDER BY Numero_Articulo_Amonestacion"
                End If
                
                oTipo.Cargar_Datos
                oTipo.gexLista.Columns(1).Width = 500
                oTipo.gexLista.Columns(2).Width = 1000
                oTipo.gexLista.Columns(3).Width = 5500
                oTipo.Show 1
                If Codigo <> "" Then
                    Me.txtCodArticulo = Trim(Codigo)
                    Me.txtDescArticulo = Trim(Descripcion)
                    Me.txtInciso = Trim(TipoAdd)
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA ARTICULOS AMONESTACION - SUSPESION"
End Sub

Public Sub Busca_Articulo_Amonestacion2(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "SELECT RTRIM(Numero_Articulo_Amonestacion) as 'Descripción' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(Me.txtCodArticulo2.Text) & "'"
                Me.txtDescArticulo2.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral3
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Codigo_Articulo_Amonestacion as 'Código', RTRIM(Numero_Articulo_Amonestacion) AS 'Descripción', (RTRIM(Numero_Inciso_Amonestacion) +' - '+ Descripcion_Inciso_Amonestacion) AS 'Inciso' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Numero_Articulo_Amonestacion LIKE '%" & Trim(Me.txtDescArticulo2.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT Codigo_Articulo_Amonestacion as 'Código', RTRIM(Numero_Articulo_Amonestacion) AS 'Descripción', (RTRIM(Numero_Inciso_Amonestacion) +' - '+ Descripcion_Inciso_Amonestacion) AS 'Inciso' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION ORDER BY Numero_Articulo_Amonestacion"
                End If
                
                oTipo.Cargar_Datos
                oTipo.gexLista.Columns(1).Width = 500
                oTipo.gexLista.Columns(2).Width = 1000
                oTipo.gexLista.Columns(3).Width = 5500
                oTipo.Show 1
                If Codigo <> "" Then
                    Me.txtCodArticulo2 = Trim(Codigo)
                    Me.txtDescArticulo2 = Trim(Descripcion)
                    Me.txtInciso2 = Trim(TipoAdd)
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA ARTICULOS AMONESTACION - SUSPESION"
End Sub

Public Sub Busca_Articulo_Amonestacion3(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "SELECT RTRIM(Numero_Articulo_Amonestacion) as 'Descripción' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(Me.txtCodArticulo3.Text) & "'"
                Me.txtDescArticulo3.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral3
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Codigo_Articulo_Amonestacion as 'Código', RTRIM(Numero_Articulo_Amonestacion) AS 'Descripción', (RTRIM(Numero_Inciso_Amonestacion) +' - '+ Descripcion_Inciso_Amonestacion) AS 'Inciso' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Numero_Articulo_Amonestacion LIKE '%" & Trim(Me.txtDescArticulo3.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT Codigo_Articulo_Amonestacion as 'Código', RTRIM(Numero_Articulo_Amonestacion) AS 'Descripción', (RTRIM(Numero_Inciso_Amonestacion) +' - '+ Descripcion_Inciso_Amonestacion) AS 'Inciso' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION ORDER BY Numero_Articulo_Amonestacion"
                End If
                
                oTipo.Cargar_Datos
                oTipo.gexLista.Columns(1).Width = 500
                oTipo.gexLista.Columns(2).Width = 1000
                oTipo.gexLista.Columns(3).Width = 5500
                oTipo.Show 1
                If Codigo <> "" Then
                    Me.txtCodArticulo3 = Trim(Codigo)
                    Me.txtDescArticulo3 = Trim(Descripcion)
                    Me.txtInciso3 = Trim(TipoAdd)
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA ARTICULOS AMONESTACION - SUSPESION"
End Sub

Public Sub Busca_Articulo_Amonestacion4(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "SELECT RTRIM(Numero_Articulo_Amonestacion) as 'Descripción' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Codigo_Articulo_Amonestacion = '" & Trim(Me.txtCodArticulo4.Text) & "'"
                Me.txtDescArticulo4.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral3
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Codigo_Articulo_Amonestacion as 'Código', RTRIM(Numero_Articulo_Amonestacion) AS 'Descripción', (RTRIM(Numero_Inciso_Amonestacion) +' - '+ Descripcion_Inciso_Amonestacion) AS 'Inciso' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION WHERE Numero_Articulo_Amonestacion LIKE '%" & Trim(Me.txtDescArticulo4.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT Codigo_Articulo_Amonestacion as 'Código', RTRIM(Numero_Articulo_Amonestacion) AS 'Descripción', (RTRIM(Numero_Inciso_Amonestacion) +' - '+ Descripcion_Inciso_Amonestacion) AS 'Inciso' FROM RRHH_ARTICULOS_AMONESTACION_SUSPENSION ORDER BY Numero_Articulo_Amonestacion"
                End If
                
                oTipo.Cargar_Datos
                oTipo.gexLista.Columns(1).Width = 500
                oTipo.gexLista.Columns(2).Width = 1000
                oTipo.gexLista.Columns(3).Width = 5500
                oTipo.Show 1
                If Codigo <> "" Then
                    Me.txtCodArticulo4 = Trim(Codigo)
                    Me.txtDescArticulo4 = Trim(Descripcion)
                    Me.txtInciso4 = Trim(TipoAdd)
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA ARTICULOS AMONESTACION - SUSPESION"
End Sub

Private Sub MostrarMotivo()
    If TxtCodAmonestacion.Text = "1" Or TxtCodAmonestacion.Text = "2" Then
        TxtObservacion.Text = ""
        TxtConsecuencia.Text = ""
        
        If Trim(txtDescArticulo.Text) = "62" And Left(txtInciso.Text, 1) = "7" Then
            TxtObservacion.Text = "Usted faltó el día ... sin justificación"
            TxtConsecuencia.Text = "demostrando su falta de compromiso con su trabajo y perjudicando en la producción."
        End If
        If Trim(txtDescArticulo.Text) = "62" And Left(txtInciso.Text, 2) = "13" Then
            TxtObservacion.Text = "Usted está incumpliendo sus funciones ya que en la semana ... no está llegando a la eficiencia mínima requerida de X%, solo está llegando al X%."
            TxtConsecuencia.Text = "Esto demuestra su falta de compromiso en su puesto de trabajo y se encuentra perjudicando a la empresa con retrasos en la entrega de mercadería y posibles perjuicios económicos."
        End If
        If Trim(txtDescArticulo.Text) = "62" And Left(txtInciso.Text, 1) = "8" Then
            TxtObservacion.Text = "Usted llegó tarde los días"
            TxtConsecuencia.Text = "demostrando su falta de compromiso y responsabilidad en su puesto de trabajo."
        End If
        If Trim(txtDescArticulo.Text) = "62" And Left(txtInciso.Text, 1) = "8" Then
            TxtObservacion.Text = "Usted llegó tarde los días"
            TxtConsecuencia.Text = "demostrando su falta de compromiso y responsabilidad en su puesto de trabajo."
        End If
    End If
End Sub

Private Sub MostrarMotivoNew()
    If TxtCodAmonestacion.Text = "3" And Tipo = "I" Then
        TxtObservacion.Text = ""
        TxtConsecuencia.Text = ""
        
        If Trim(Txt_des_tipo_ing.Text) <> "" Then
            TxtObservacion.Text = "Señor(a) " & Trim(Txt_des_tipo_ing.Text) & " mediante la presente comunicación, y al amparo de lo previsto por el artículo 9° del Decreto Supremo N° 003-97-TR, Texto Único Ordenado del D. Leg. N° 728, Ley de Productividad y Competitividad Laboral, cumplimos con señalar lo siguiente: X%"
        End If
        
        If Trim(txtCodArticulo.Text) <> "" Then
            TxtObservacion.Text = TxtObservacion.Text & vbCrLf & vbCrLf & "Artículo " & Trim(txtDescArticulo.Text) & " Inciso " & Trim(Mid(Trim(txtInciso.Text), 1, InStr(1, Trim(txtInciso.Text), "-") - 2)) & " " & Chr(34) & Trim(Mid(Trim(txtInciso.Text), InStr(1, Trim(txtInciso.Text), "-") + 2, 2500)) & Chr(34)
        End If
        
        If Trim(txtCodArticulo2.Text) <> "" Then
            TxtObservacion.Text = TxtObservacion.Text & ", Artículo " & Trim(txtDescArticulo2.Text) & " Inciso " & Trim(Mid(Trim(txtInciso2.Text), 1, InStr(1, Trim(txtInciso2.Text), "-") - 2)) & " " & Chr(34) & Trim(Mid(Trim(txtInciso2.Text), InStr(1, Trim(txtInciso2.Text), "-") + 2, 2500)) & Chr(34)
        End If
        
        If Trim(txtCodArticulo3.Text) <> "" Then
            TxtObservacion.Text = TxtObservacion.Text & ", Artículo " & Trim(txtDescArticulo3.Text) & " Inciso " & Trim(Mid(Trim(txtInciso3.Text), 1, InStr(1, Trim(txtInciso3.Text), "-") - 2)) & " " & Chr(34) & Trim(Mid(Trim(txtInciso3.Text), InStr(1, Trim(txtInciso3.Text), "-") + 2, 2500)) & Chr(34)
        End If
        
        If Trim(txtCodArticulo4.Text) <> "" Then
            TxtObservacion.Text = TxtObservacion.Text & ", Artículo " & Trim(txtDescArticulo4.Text) & " Inciso " & Trim(Mid(Trim(txtInciso4.Text), 1, InStr(1, Trim(txtInciso4.Text), "-") - 2)) & " " & Chr(34) & Trim(Mid(Trim(txtInciso4.Text), InStr(1, Trim(txtInciso4.Text), "-") + 2, 2500)) & Chr(34)
        End If
        
        TxtConsecuencia.Text = "No obstante, la empresa lo exhorta a no cometer faltas de similar naturaleza de lo contrario se verá obligada a sancionarlo con medidas muy severas de acuerdo a las normas laborales vigentes. X%"
        
    End If
    If TxtCodAmonestacion.Text = "4" And Tipo = "I" Then
        TxtObservacion.Text = ""
        TxtConsecuencia.Text = ""
        Dim dFechaInicio As String, dFechaFin As String, sFechas As String, sDias As String
        
        If Trim(Txt_des_tipo_ing.Text) <> "" Then
            TxtObservacion.Text = "Señor " & Trim(Txt_des_tipo_ing.Text) & " mediante la presente comunicación, y al amparo de lo previsto por el artículo 9° del Decreto Supremo N° 003-97-TR, Texto Único Ordenado del D. Leg. N° 728, Ley de Productividad y Competitividad Laboral, cumplimos con señalar lo siguiente: X%"
        End If
        
        If Trim(txtCodArticulo.Text) <> "" Then
            TxtObservacion.Text = TxtObservacion.Text & vbCrLf & vbCrLf & "Artículo " & Trim(txtDescArticulo.Text) & " Inciso " & Trim(Mid(Trim(txtInciso.Text), 1, InStr(1, Trim(txtInciso.Text), "-") - 2)) & " " & Chr(34) & Trim(Mid(Trim(txtInciso.Text), InStr(1, Trim(txtInciso.Text), "-") + 2, 2500)) & Chr(34)
        End If
        
        If Trim(txtCodArticulo2.Text) <> "" Then
            TxtObservacion.Text = TxtObservacion.Text & ", Artículo " & Trim(txtDescArticulo2.Text) & " Inciso " & Trim(Mid(Trim(txtInciso2.Text), 1, InStr(1, Trim(txtInciso2.Text), "-") - 2)) & " " & Chr(34) & Trim(Mid(Trim(txtInciso2.Text), InStr(1, Trim(txtInciso2.Text), "-") + 2, 2500)) & Chr(34)
        End If
        
        If Trim(txtCodArticulo3.Text) <> "" Then
            TxtObservacion.Text = TxtObservacion.Text & ", Artículo " & Trim(txtDescArticulo3.Text) & " Inciso " & Trim(Mid(Trim(txtInciso3.Text), 1, InStr(1, Trim(txtInciso3.Text), "-") - 2)) & " " & Chr(34) & Trim(Mid(Trim(txtInciso3.Text), InStr(1, Trim(txtInciso3.Text), "-") + 2, 2500)) & Chr(34)
        End If
        
        If Trim(txtCodArticulo4.Text) <> "" Then
            TxtObservacion.Text = TxtObservacion.Text & ", Artículo " & Trim(txtDescArticulo4.Text) & " Inciso " & Trim(Mid(Trim(txtInciso4.Text), 1, InStr(1, Trim(txtInciso4.Text), "-") - 2)) & " " & Chr(34) & Trim(Mid(Trim(txtInciso4.Text), InStr(1, Trim(txtInciso4.Text), "-") + 2, 2500)) & Chr(34)
        End If
        
        dFechaInicio = Format(RegFechaInicio.Value, "dd/mm/yyyy")
        dFechaFin = Format(RegFechaFin.Value, "dd/mm/yyyy")

        If dFechaInicio = dFechaFin Then
            sFechas = "el día " & CStr(dFechaInicio)
            sDias = Trim(UCase(EnLetras(DateDiff("d", RegFechaInicio.Value, RegFechaFin.Value) + 1))) & " (" & String(2 - Len(DateDiff("d", RegFechaInicio.Value, RegFechaFin.Value) + 1), "0") & DateDiff("d", RegFechaInicio.Value, RegFechaFin.Value) + 1 & ")"
        Else
            sFechas = "desde el día " & CStr(dFechaInicio) & " hasta el día " & CStr(dFechaFin)
            sDias = Trim(UCase(EnLetras(DateDiff("d", RegFechaInicio.Value, RegFechaFin.Value) + 1))) & " (" & String(2 - Len(DateDiff("d", RegFechaInicio.Value, RegFechaFin.Value) + 1), "0") & DateDiff("d", RegFechaInicio.Value, RegFechaFin.Value) + 1 & ")"
        End If

        TxtConsecuencia.Text = "Por lo tanto, la empresa ha tomado muy en serio evitar que estas irregularidades se sigan manteniendo con los colaboradores; Más aún; si el puesto de trabajo es de suma importancia; En tal sentido, por observar que usted es reincidente será sancionada con una SUSPENSIÓN SIN GOCE DE HABER, por " & sDias & " días consecutivos los mismos que se harán efectivo " & sFechas & "." & _
        vbCrLf & vbCrLf & "No obstante, la empresa lo exhorta a no cometer faltas de similar naturaleza de lo contrario se verá obligada a sancionarlo con medidas muy severas de acuerdo a las normas laborales vigentes. X% "
        

    End If
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodigo.Text) = "" Then
            Call Me.BUSCA_OPERARIO(3)
        Else
            Call Me.BUSCA_OPERARIO(1)
        End If
    End If
End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_OPERARIO(2)
    End If
End Sub

Public Sub BUSCA_OPERARIO(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Apellido_Paterno + ' ' + Apellido_Materno + ', ' + Nombre_Trabajador AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.Txt_Fabrica_Ingreso & "' AND Tip_Trabajador + Cod_Trabajador = '" & Trim(Me.txtCodigo.Text) & "' AND FEC_CESE IS NULL"
                    Me.txtNombre.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Trabajador + Cod_Trabajador AS 'Código',Apellido_Paterno + ' ' + Apellido_Materno + ', ' + Nombre_Trabajador AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.Txt_Fabrica_Ingreso & "' AND (Nombre_Trabajador + Apellido_Paterno) LIKE '%" & Trim(Me.txtNombre.Text) & "%' AND FEC_CESE IS NULL"
                    Else
                        oTipo.sQuery = "SELECT Tip_Trabajador + Cod_Trabajador AS 'Código',Apellido_Paterno + ' ' + Apellido_Materno + ', ' + Nombre_Trabajador AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.Txt_Fabrica_Ingreso & "' AND FEC_CESE IS NULL"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCodigo.Text = Trim(Codigo)
                        Me.txtNombre.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    TxtObservacion.SetFocus
End Sub

Public Sub BUSCA_TRABAJADOR(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Apellido_Paterno + ' ' + Apellido_Materno + ', ' + Nombre_Trabajador AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.Txt_Fabrica_Ingreso & "' AND Tip_Trabajador + Cod_Trabajador = '" & Trim(Me.txtCodSolicita.Text) & "' AND FEC_CESE IS NULL"
                    Me.txtNomSolicita.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Trabajador + Cod_Trabajador AS 'Código',Apellido_Paterno + ' ' + Apellido_Materno + ', ' + Nombre_Trabajador AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.Txt_Fabrica_Ingreso & "' AND (Nombre_Trabajador + Apellido_Paterno) LIKE '%" & Trim(Me.txtNomSolicita.Text) & "%' AND FEC_CESE IS NULL"
                    Else
                        oTipo.sQuery = "SELECT Tip_Trabajador + Cod_Trabajador AS 'Código',Apellido_Paterno + ' ' + Apellido_Materno + ', ' + Nombre_Trabajador AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.Txt_Fabrica_Ingreso & "' AND FEC_CESE IS NULL"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCodSolicita.Text = Trim(Codigo)
                        Me.txtNomSolicita.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    TxtObservacion.SetFocus
End Sub

Public Sub BUSCA_AREA(Tipo As Integer)
    Select Case Tipo
    Case 1:
        strSQL = "SELECT RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO WHERE RH_Cod_Area_Grupo = '" & Trim(Me.txtCod_Area.Text) & "' ORDER BY RH_Des_Area_Grupo"
        Me.txtNombre_Area.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        If Tipo = 2 Then
            oTipo.sQuery = "SELECT RH_Cod_Area_Grupo as 'Código', RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO WHERE RH_Des_Area_Grupo LIKE '%" & Trim(Me.txtNombre_Area.Text) & "%' ORDER BY RH_Des_Area_Grupo"
        Else
            oTipo.sQuery = "SELECT RH_Cod_Area_Grupo as 'Código', RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO ORDER BY RH_Des_Area_Grupo"
        End If
        
        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtCod_Area.Text = Trim(Codigo)
            Me.txtNombre_Area.Text = Trim(Descripcion)
            Codigo = "": Descripcion = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
End Sub

Sub Sedes_Grilla()
On Error GoTo hand
    Dim SSQL As String

    SSQL = "EXEC RRHH_MUESTRA_PLANTA"

    Set GridEX2.ADORecordset = CargarRecordSetDesconectado(SSQL, cCONNECT)
    Configurar_Grilla_Sedes
    Exit Sub
hand:
ErrorHandler err, "CARGAR GRILLA"
End Sub

Sub Configurar_Grilla_Sedes()
    With GridEX2
        .Columns("Codigo").Visible = False
        .Columns("Descripcion").Width = 2750
    End With
    
    With GridEX2.Columns("Sel")
      .TextAlignment = jgexAlignCenter
      .ColumnType = jgexCheckBox
      .EditType = jgexEditCheckBox
      .Width = 500
    End With
End Sub

Sub Total_Seleccionados()
    Dim i As Integer, NroReg As Integer
    NroReg = GridEX2.RowCount
    GridEX2.MoveFirst
    
    sSedes = ""
    For i = 1 To NroReg
        If GridEX2.Value(GridEX2.Columns("SEL").Index) Then
            sSedes = Trim(sSedes) + "," + Trim(GridEX2.Value(GridEX2.Columns("Codigo").Index))
        End If
        GridEX2.MoveNext
    Next i
End Sub

Sub Descartar()
GridEX2.Row = 1
Dim i As Long
    For i = 1 To GridEX2.RowCount
        GridEX2.Value(GridEX2.Columns("SEL").Index) = "0"
        GridEX2.MoveNext
    Next
GridEX2.Row = 1
End Sub

Public Function EnLetras(numero As String) As String

    Dim B, paso As Integer

    Dim expresion, entero, deci, flag As String

       

    flag = "N"

    For paso = 1 To Len(numero)

        If Mid(numero, paso, 1) = "." Then

            flag = "S"

        Else

            If flag = "N" Then

                entero = entero + Mid(numero, paso, 1) 'Extae la parte entera del numero

            Else

                deci = deci + Mid(numero, paso, 1) 'Extrae la parte decimal del numero

            End If

        End If

    Next paso

   

    If Len(deci) = 1 Then

        deci = deci & "0"

    End If

   

    flag = "N"

    If Val(numero) >= -999999999 And Val(numero) <= 999999999 Then 'si el numero esta dentro de 0 a 999.999.999

        For paso = Len(entero) To 1 Step -1

            B = Len(entero) - (paso - 1)

            Select Case paso

            Case 3, 6, 9

                Select Case Mid(entero, B, 1)

                    Case "1"

                        If Mid(entero, B + 1, 1) = "0" And Mid(entero, B + 2, 1) = "0" Then

                            expresion = expresion & "cien "

                        Else

                            expresion = expresion & "ciento "

                        End If

                    Case "2"

                        expresion = expresion & "doscientos "

                    Case "3"

                        expresion = expresion & "trescientos "

                    Case "4"

                        expresion = expresion & "cuatrocientos "

                    Case "5"

                        expresion = expresion & "quinientos "

                    Case "6"

                        expresion = expresion & "seiscientos "

                    Case "7"

                        expresion = expresion & "setecientos "

                    Case "8"

                        expresion = expresion & "ochocientos "

                    Case "9"

                        expresion = expresion & "novecientos "

                End Select

               

            Case 2, 5, 8

                Select Case Mid(entero, B, 1)

                    Case "1"

                        If Mid(entero, B + 1, 1) = "0" Then

                            flag = "S"

                            expresion = expresion & "diez "

                        End If

                        If Mid(entero, B + 1, 1) = "1" Then

                            flag = "S"

                            expresion = expresion & "once "

                        End If

                        If Mid(entero, B + 1, 1) = "2" Then

                            flag = "S"

                            expresion = expresion & "doce "

                        End If

                        If Mid(entero, B + 1, 1) = "3" Then

                            flag = "S"

                            expresion = expresion & "trece "

                        End If

                        If Mid(entero, B + 1, 1) = "4" Then

                            flag = "S"

                            expresion = expresion & "catorce "

                        End If

                        If Mid(entero, B + 1, 1) = "5" Then

                            flag = "S"

                            expresion = expresion & "quince "

                        End If

                        If Mid(entero, B + 1, 1) > "5" Then

                            flag = "N"

                            expresion = expresion & "dieci"

                        End If

               

                    Case "2"

                        If Mid(entero, B + 1, 1) = "0" Then

                            expresion = expresion & "veinte "

                            flag = "S"

                        Else

                            expresion = expresion & "veinti"

                            flag = "N"

                        End If

                   

                    Case "3"

                        If Mid(entero, B + 1, 1) = "0" Then

                            expresion = expresion & "treinta "

                            flag = "S"

                        Else

                            expresion = expresion & "treinta y "

                            flag = "N"

                        End If

               

                    Case "4"

                        If Mid(entero, B + 1, 1) = "0" Then

                            expresion = expresion & "cuarenta "

                            flag = "S"

                        Else

                            expresion = expresion & "cuarenta y "

                            flag = "N"

                        End If

               

                    Case "5"

                        If Mid(entero, B + 1, 1) = "0" Then

                            expresion = expresion & "cincuenta "

                            flag = "S"

                        Else

                            expresion = expresion & "cincuenta y "

                            flag = "N"

                        End If

               

                    Case "6"

                        If Mid(entero, B + 1, 1) = "0" Then

                            expresion = expresion & "sesenta "

                            flag = "S"

                        Else

                            expresion = expresion & "sesenta y "

                            flag = "N"

                        End If

               

                    Case "7"

                        If Mid(entero, B + 1, 1) = "0" Then

                            expresion = expresion & "setenta "

                            flag = "S"

                        Else

                            expresion = expresion & "setenta y "

                            flag = "N"

                        End If

               

                    Case "8"

                        If Mid(entero, B + 1, 1) = "0" Then

                            expresion = expresion & "ochenta "

                            flag = "S"

                        Else

                            expresion = expresion & "ochenta y "

                            flag = "N"

                        End If

               

                    Case "9"

                        If Mid(entero, B + 1, 1) = "0" Then

                            expresion = expresion & "noventa "

                            flag = "S"

                        Else

                            expresion = expresion & "noventa y "

                            flag = "N"

                        End If

                End Select

               

            Case 1, 4, 7

                Select Case Mid(entero, B, 1)

                    Case "1"

                        If flag = "N" Then

                            If paso = 1 Then

                                expresion = expresion & "uno "

                            Else

                                expresion = expresion & "un "

                            End If

                        End If

                    Case "2"

                        If flag = "N" Then

                            expresion = expresion & "dos "

                        End If

                    Case "3"

                        If flag = "N" Then

                            expresion = expresion & "tres "

                        End If

                    Case "4"

                        If flag = "N" Then

                            expresion = expresion & "cuatro "

                        End If

                    Case "5"

                        If flag = "N" Then

                            expresion = expresion & "cinco "

                        End If

                    Case "6"

                        If flag = "N" Then

                            expresion = expresion & "seis "

                        End If

                    Case "7"

                        If flag = "N" Then

                            expresion = expresion & "siete "

                        End If

                    Case "8"

                        If flag = "N" Then

                            expresion = expresion & "ocho "

                        End If

                    Case "9"

                        If flag = "N" Then

                            expresion = expresion & "nueve "

                        End If

                End Select

            End Select

            If paso = 4 Then

                If Mid(entero, 6, 1) <> "0" Or Mid(entero, 5, 1) <> "0" Or Mid(entero, 4, 1) <> "0" Or (Mid(entero, 6, 1) = "0" And Mid(entero, 5, 1) = "0" And Mid(entero, 4, 1) = "0" And Len(entero) <= 6) Then

                    expresion = expresion & "mil "

                End If

            End If

            If paso = 7 Then

                If Len(entero) = 7 And Mid(entero, 1, 1) = "1" Then

                    expresion = expresion & "millón "

                Else

                    expresion = expresion & "millones "

                End If

            End If

        Next paso

       

        If deci <> "" Then

            If Mid(entero, 1, 1) = "-" Then 'si el numero es negativo

                EnLetras = "menos " & expresion & "con " & deci ' & "/100"

            Else

                EnLetras = expresion & "con " & deci ' & "/100"

            End If

        Else

            If Mid(entero, 1, 1) = "-" Then 'si el numero es negativo

                EnLetras = "menos " & expresion

            Else

                EnLetras = expresion

            End If

        End If

    Else 'si el numero a convertir esta fuera del rango superior e inferior

        EnLetras = ""

    End If

End Function

Public Sub BUSCA_TIPOFALTA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
            strSQL = "SELECT Des_TipoFalta as 'Descripción' FROM  RRHH_TIPOFALTA_AMONESTACION WHERE Cod_TipoFalta = '" & Trim(Me.txtCodTipoFalta.Text) & "'"
            Me.Txt_Des_ing.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim Rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.sQuery = "SELECT Cod_TipoFalta as 'Código', Des_TipoFalta as 'Descripción' FROM RRHH_TIPOFALTA_AMONESTACION WHERE Des_TipoFalta LIKE '%" & Trim(Me.txtDesTipoFalta.Text) & "%' "
            Else
                oTipo.sQuery = "SELECT Cod_TipoFalta as 'Código', Des_TipoFalta AS 'Descripción' FROM RRHH_TIPOFALTA_AMONESTACION ORDER BY Des_TipoFalta"
            End If
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                Me.txtCodTipoFalta.Text = Trim(Codigo)
                Me.txtDesTipoFalta.Text = Trim(Descripcion)
            End If
            Set oTipo = Nothing
            Set Rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO FALTA"
End Sub

Private Sub chkTodos_Click()
    Dim nTotalRow As Long
    Dim valor As String
    Dim i As Long
    
    nTotalRow = GridEX1.RowCount
    
    If nTotalRow > 0 Then
        If chkTodos.Value = Checked Then
            valor = "1"
        Else
            valor = "0"
        End If
        
        GridEX1.MoveFirst
        
        For i = 1 To nTotalRow
            Me.GridEX1.Value(GridEX1.Columns("sel").Index) = valor
            GridEX1.MoveNext
        Next
        GridEX1.MoveFirst
        GridEX1.Update
    Else
        MsgBox "No existen registros", vbCritical, "Atención"
        Exit Sub
    End If
End Sub
