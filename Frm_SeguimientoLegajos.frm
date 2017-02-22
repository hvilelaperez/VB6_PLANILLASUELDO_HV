VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_SeguimientoLegajos 
   Caption         =   "Control de Legajos"
   ClientHeight    =   8325
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   17370
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8325
   ScaleWidth      =   17370
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkDigitalizado 
      Caption         =   "DIGITALIZADO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   11550
      TabIndex        =   70
      Top             =   7200
      Width           =   1995
   End
   Begin VB.CheckBox chkLegajo 
      Caption         =   "ENTREGA DE LEGAJO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   11535
      TabIndex        =   57
      Top             =   6780
      Width           =   1995
   End
   Begin VB.CheckBox ChkTodos 
      Caption         =   "TODOS"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   210
      Left            =   11535
      TabIndex        =   56
      Top             =   3840
      Width           =   885
   End
   Begin VB.CheckBox CheckTodas 
      Caption         =   "TODOS"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   210
      Left            =   11535
      TabIndex        =   55
      Top             =   480
      Width           =   885
   End
   Begin VB.Frame FraVariables 
      Enabled         =   0   'False
      Height          =   2655
      Left            =   11295
      TabIndex        =   33
      Top             =   4020
      Width           =   5925
      Begin VB.CheckBox chkRecibo 
         Caption         =   "RECIBO DE SERVICIOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   40
         Top             =   1920
         Width           =   2235
      End
      Begin VB.CheckBox chkCV 
         Caption         =   "CURRICULUM VITAE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   39
         Top             =   930
         Width           =   2235
      End
      Begin VB.CheckBox chkDni 
         Caption         =   "DOC. IDENTIDAD"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   38
         Top             =   270
         Width           =   2235
      End
      Begin VB.CheckBox chkFormato 
         Caption         =   "FORMATO DOC. IDENTIDAD"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   37
         Top             =   600
         Width           =   2685
      End
      Begin VB.CheckBox chkAntecedentes 
         Caption         =   "ANTECEDENTES POLICIALES"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   36
         Top             =   1260
         Width           =   2625
      End
      Begin VB.CheckBox chkContrato 
         Caption         =   "CONTRATO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   35
         Top             =   2250
         Width           =   1335
      End
      Begin VB.CheckBox chkEvaluacionPsico 
         Caption         =   "EVALUACION PSICOLOGICA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   34
         Top             =   1590
         Width           =   2595
      End
      Begin MSComCtl2.DTPicker dtpFecEntregaCV 
         Height          =   285
         Left            =   4230
         TabIndex        =   41
         Top             =   900
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   67698689
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFecEntregaDNI 
         Height          =   285
         Left            =   4230
         TabIndex        =   42
         Top             =   240
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   67698689
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFecEntregaRecibo 
         Height          =   285
         Left            =   4230
         TabIndex        =   43
         Top             =   1890
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   67698689
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFecEntregaFOR 
         Height          =   285
         Left            =   4230
         TabIndex        =   44
         Top             =   570
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   67698689
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFecEntregaAP 
         Height          =   285
         Left            =   4230
         TabIndex        =   45
         Top             =   1230
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   67698689
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFecEntregaCO 
         Height          =   285
         Left            =   4230
         TabIndex        =   46
         Top             =   2220
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   67698689
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFecEntregaEP 
         Height          =   285
         Left            =   4230
         TabIndex        =   47
         Top             =   1560
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   67698689
         CurrentDate     =   38785
      End
      Begin VB.Label lblEntregaRecibo 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Entrega:"
         Height          =   195
         Left            =   3000
         TabIndex        =   54
         Top             =   1935
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lblEntregaEP 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Entrega:"
         Height          =   195
         Left            =   3000
         TabIndex        =   53
         Top             =   1605
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lblEntregaCO 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Entrega:"
         Height          =   195
         Left            =   3000
         TabIndex        =   52
         Top             =   2265
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lblEntregaAP 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Entrega:"
         Height          =   195
         Left            =   3000
         TabIndex        =   51
         Top             =   1275
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lblEntregaFOR 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Entrega:"
         Height          =   195
         Left            =   3000
         TabIndex        =   50
         Top             =   615
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lblEntregaDNI 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Entrega:"
         Height          =   195
         Left            =   3000
         TabIndex        =   49
         Top             =   285
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lblEntregaCV 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Entrega:"
         Height          =   195
         Left            =   3000
         TabIndex        =   48
         Top             =   945
         Visible         =   0   'False
         Width           =   1095
      End
   End
   Begin VB.Frame FraFijos 
      Enabled         =   0   'False
      Height          =   3045
      Left            =   11295
      TabIndex        =   24
      Top             =   660
      Width           =   4785
      Begin VB.CheckBox chkComunicado 
         Caption         =   "COMUNICADO DE ENTREGA DE DOC. DIGITALES"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   32
         Top             =   2100
         Width           =   3885
      End
      Begin VB.CheckBox chkRit 
         Caption         =   "RIT"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   31
         Top             =   2400
         Width           =   855
      End
      Begin VB.CheckBox chkSeguridad 
         Caption         =   "SEGURIDAD Y SALUD EN EL TRABAJO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   30
         Top             =   1770
         Width           =   3255
      End
      Begin VB.CheckBox chkBoletin 
         Caption         =   "BOLETIN INFORMATIVO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   29
         Top             =   1470
         Width           =   3255
      End
      Begin VB.CheckBox chkPension 
         Caption         =   "ELECCION DE SISTEMA DE PENSION"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   28
         Top             =   1170
         Width           =   3255
      End
      Begin VB.CheckBox chkDeclaracion 
         Caption         =   "DECLARACION JURADA DE DOMICILIO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   27
         Top             =   870
         Width           =   3255
      End
      Begin VB.CheckBox chkSolicitud 
         Caption         =   "SOLICITUD DE EMPLEO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   26
         Top             =   570
         Width           =   2235
      End
      Begin VB.CheckBox chkFicha 
         Caption         =   "FICHA DE EVALUACION"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   25
         Top             =   270
         Width           =   2235
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1845
      Left            =   45
      TabIndex        =   6
      Top             =   -30
      Width           =   11205
      Begin VB.Frame Frame3 
         Caption         =   "Estado"
         Height          =   555
         Left            =   7740
         TabIndex        =   66
         Top             =   1200
         Width           =   3285
         Begin VB.OptionButton optEntregado 
            Caption         =   "Entregado"
            Height          =   255
            Left            =   2100
            TabIndex        =   69
            Top             =   240
            Width           =   1035
         End
         Begin VB.OptionButton optPendiente 
            Caption         =   "Pendiente"
            Height          =   255
            Left            =   960
            TabIndex        =   68
            Top             =   240
            Width           =   1125
         End
         Begin VB.OptionButton optTodos 
            Caption         =   "Todos"
            Height          =   255
            Left            =   90
            TabIndex        =   67
            Top             =   240
            Value           =   -1  'True
            Width           =   885
         End
      End
      Begin VB.CommandButton cmdSedes 
         Caption         =   "..."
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
         Left            =   3240
         TabIndex        =   65
         Top             =   810
         Width           =   405
      End
      Begin VB.CommandButton cmdCerrar 
         Caption         =   "X"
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
         Left            =   7230
         TabIndex        =   64
         Top             =   240
         Visible         =   0   'False
         Width           =   375
      End
      Begin GridEX20.GridEX GridEX2 
         Height          =   1545
         Left            =   3960
         TabIndex        =   63
         Top             =   210
         Visible         =   0   'False
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   2725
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
         FormatStyle(1)  =   "Frm_SeguimientoLegajos.frx":0000
         FormatStyle(2)  =   "Frm_SeguimientoLegajos.frx":0138
         FormatStyle(3)  =   "Frm_SeguimientoLegajos.frx":01E8
         FormatStyle(4)  =   "Frm_SeguimientoLegajos.frx":029C
         FormatStyle(5)  =   "Frm_SeguimientoLegajos.frx":0374
         FormatStyle(6)  =   "Frm_SeguimientoLegajos.frx":042C
         FormatStyle(7)  =   "Frm_SeguimientoLegajos.frx":050C
         ImageCount      =   0
         PrinterProperties=   "Frm_SeguimientoLegajos.frx":052C
      End
      Begin VB.Frame Frame2 
         Height          =   795
         Left            =   7860
         TabIndex        =   12
         Top             =   150
         Width           =   795
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "N : NO"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   180
            TabIndex        =   14
            Top             =   450
            Width           =   450
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "S : SI"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   180
            TabIndex        =   13
            Top             =   210
            Width           =   360
         End
      End
      Begin VB.CheckBox chkCesados 
         Caption         =   "Cesados"
         Height          =   285
         Left            =   9630
         TabIndex        =   11
         Top             =   210
         Width           =   975
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   1170
         Width           =   1455
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Planilla"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   210
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3240
         MaxLength       =   1
         TabIndex        =   2
         Top             =   1155
         Width           =   420
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3675
         MaxLength       =   4
         TabIndex        =   3
         Top             =   1155
         Width           =   780
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4515
         TabIndex        =   4
         Top             =   1155
         Width           =   3105
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3240
         MaxLength       =   3
         TabIndex        =   0
         Top             =   210
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   3960
         TabIndex        =   8
         Top             =   210
         Width           =   2595
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   3960
         TabIndex        =   7
         Top             =   510
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   3240
         TabIndex        =   1
         Top             =   510
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButtX 
         Height          =   585
         Left            =   9570
         TabIndex        =   5
         Top             =   540
         Width           =   1245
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
      Begin MSComCtl2.DTPicker dtpFechaIni 
         Height          =   285
         Left            =   3225
         TabIndex        =   15
         Top             =   1470
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   503
         _Version        =   393216
         Format          =   67698691
         CurrentDate     =   37887
      End
      Begin MSComCtl2.DTPicker dtpFechaFin 
         Height          =   285
         Left            =   6255
         TabIndex        =   16
         Top             =   1470
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   503
         _Version        =   393216
         Format          =   67698691
         CurrentDate     =   37887
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Planta:"
         Height          =   195
         Left            =   1920
         TabIndex        =   23
         Top             =   870
         Width           =   495
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Fecha de Ingreso"
         Height          =   195
         Left            =   150
         TabIndex        =   22
         Top             =   1530
         Width           =   1245
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Hasta:"
         Height          =   195
         Left            =   5310
         TabIndex        =   21
         Top             =   1545
         Width           =   465
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Desde:"
         Height          =   195
         Left            =   1920
         TabIndex        =   20
         Top             =   1545
         Width           =   510
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   1920
         TabIndex        =   19
         Top             =   1200
         Width           =   810
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   1920
         TabIndex        =   18
         Top             =   210
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador:"
         Height          =   195
         Left            =   1920
         TabIndex        =   17
         Top             =   510
         Width           =   1170
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6405
      Left            =   45
      TabIndex        =   58
      Top             =   1830
      Width           =   11205
      _ExtentX        =   19764
      _ExtentY        =   11298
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
      Column(1)       =   "Frm_SeguimientoLegajos.frx":0704
      Column(2)       =   "Frm_SeguimientoLegajos.frx":07CC
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_SeguimientoLegajos.frx":0870
      FormatStyle(2)  =   "Frm_SeguimientoLegajos.frx":09A8
      FormatStyle(3)  =   "Frm_SeguimientoLegajos.frx":0A58
      FormatStyle(4)  =   "Frm_SeguimientoLegajos.frx":0B0C
      FormatStyle(5)  =   "Frm_SeguimientoLegajos.frx":0BE4
      FormatStyle(6)  =   "Frm_SeguimientoLegajos.frx":0C9C
      ImageCount      =   0
      PrinterProperties=   "Frm_SeguimientoLegajos.frx":0D7C
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   11535
      TabIndex        =   59
      Top             =   7710
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"Frm_SeguimientoLegajos.frx":0F54
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker dtpFecEntregaLEG 
      Height          =   285
      Left            =   13605
      TabIndex        =   60
      Top             =   6780
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   503
      _Version        =   393216
      CheckBox        =   -1  'True
      Format          =   67698689
      CurrentDate     =   38785
   End
   Begin MSComCtl2.DTPicker dtpFecEntregaDIG 
      Height          =   285
      Left            =   13620
      TabIndex        =   71
      Top             =   7200
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   503
      _Version        =   393216
      CheckBox        =   -1  'True
      Format          =   67698689
      CurrentDate     =   38785
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Trabajador:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   11325
      TabIndex        =   62
      Top             =   120
      Width           =   1065
   End
   Begin VB.Label lblNombre 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   12435
      TabIndex        =   61
      Top             =   120
      Width           =   45
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   11325
      Top             =   7710
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_SeguimientoLegajos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sopcion As String
Dim stipo As String
Dim stip_Trabajador  As String
Dim scod_trabajador  As String
Dim sCesados As String
Dim sSedes As String
Public TipoAdd As String
Public strSQL As String
Public Codigo As String
Public Descripcion As String

Private Sub Form_Load()
    sopcion = "1"
    sCesados = "N"
    dtpFechaIni.Value = "01/01/2021"
    dtpFechaFin.Value = Date
    dtpFecEntregaCV.Value = Date
    dtpFecEntregaDNI.Value = Date
    dtpFecEntregaRecibo.Value = Date
    dtpFecEntregaFOR.Value = Date
    dtpFecEntregaAP.Value = Date
    dtpFecEntregaCO.Value = Date
    dtpFecEntregaEP.Value = Date
    dtpFecEntregaLEG.Value = Date
    dtpFecEntregaDIG.Value = Date
'    dtpFecEntregaCV = ""
'    dtpFecEntregaDNI = ""
'    dtpFecEntregaRecibo = ""
'    dtpFecEntregaFOR = ""
'    dtpFecEntregaAP = ""
'    dtpFecEntregaCO = ""
'    dtpFecEntregaEP = ""
'    dtpFecEntregaLEG = ""
'    dtpFecEntregaDIG = ""
End Sub

Private Sub chkCesados_Click()
    If chkCesados.Value = 1 Then
        sCesados = "S"
    Else
        sCesados = "N"
    End If
End Sub

Private Sub CheckTodas_Click()
    If CheckTodas.Value = 1 Then
        chkFicha.Value = 1
        chkSolicitud.Value = 1
        chkDeclaracion.Value = 1
        chkPension.Value = 1
        chkBoletin.Value = 1
        chkSeguridad.Value = 1
        chkComunicado.Value = 1
        chkRit.Value = 1
    Else
        chkFicha.Value = 0
        chkSolicitud.Value = 0
        chkDeclaracion.Value = 0
        chkPension.Value = 0
        chkBoletin.Value = 0
        chkSeguridad.Value = 0
        chkComunicado.Value = 0
        chkRit.Value = 0
    End If
End Sub

Private Sub ChkTodos_Click()
    If ChkTodos.Value = 1 Then
        chkDni.Value = 1
        chkFormato.Value = 1
        chkCV.Value = 1
        chkAntecedentes.Value = 1
        chkRecibo.Value = 1
        chkContrato.Value = 1
        
        lblEntregaDNI.Visible = True
        lblEntregaFOR.Visible = True
        lblEntregaCV.Visible = True
        lblEntregaAP.Visible = True
        lblEntregaRecibo.Visible = True
        lblEntregaCO.Visible = True
        
        dtpFecEntregaDNI.Visible = True
        dtpFecEntregaFOR.Visible = True
        dtpFecEntregaCV.Visible = True
        dtpFecEntregaAP.Visible = True
        dtpFecEntregaRecibo.Visible = True
        dtpFecEntregaCO.Visible = True
        
        dtpFecEntregaDNI.Value = Date
        dtpFecEntregaFOR.Value = Date
        dtpFecEntregaCV.Value = Date
        dtpFecEntregaAP.Value = Date
        dtpFecEntregaRecibo.Value = Date
        dtpFecEntregaCO.Value = Date
        
    Else
        chkDni.Value = 0
        chkFormato.Value = 0
        chkCV.Value = 0
        chkAntecedentes.Value = 0
        chkRecibo.Value = 0
        chkContrato.Value = 0
        
        lblEntregaDNI.Visible = False
        lblEntregaFOR.Visible = False
        lblEntregaCV.Visible = False
        lblEntregaAP.Visible = False
        lblEntregaRecibo.Visible = False
        lblEntregaCO.Visible = False
        
        dtpFecEntregaDNI.Visible = False
        dtpFecEntregaFOR.Visible = False
        dtpFecEntregaCV.Visible = False
        dtpFecEntregaAP.Visible = False
        dtpFecEntregaRecibo.Visible = False
        dtpFecEntregaCO.Visible = False
        
        dtpFecEntregaDNI = ""
        dtpFecEntregaFOR = ""
        dtpFecEntregaCV = ""
        dtpFecEntregaAP = ""
        dtpFecEntregaRecibo = ""
        dtpFecEntregaCO = ""
    End If
End Sub

Private Sub chkAntecedentes_Click()
    If chkAntecedentes.Value = 1 Then
        lblEntregaAP.Visible = True
        dtpFecEntregaAP.Visible = True
        dtpFecEntregaAP.Value = Date
    Else
        lblEntregaAP.Visible = False
        dtpFecEntregaAP.Visible = False
        dtpFecEntregaAP = ""
    End If
End Sub

Private Sub chkContrato_Click()
    If chkContrato.Value = 1 Then
        lblEntregaCO.Visible = True
        dtpFecEntregaCO.Visible = True
        dtpFecEntregaCO.Value = Date
    Else
        lblEntregaCO.Visible = False
        dtpFecEntregaCO.Visible = False
        dtpFecEntregaCO = ""
    End If
End Sub

Private Sub chkCV_Click()
    If chkCV.Value = 1 Then
        lblEntregaCV.Visible = True
        dtpFecEntregaCV.Visible = True
        dtpFecEntregaCV.Value = Date
    Else
        lblEntregaCV.Visible = False
        dtpFecEntregaCV.Visible = False
        dtpFecEntregaCV = ""
    End If
End Sub

Private Sub chkDni_Click()
    If chkDni.Value = 1 Then
        lblEntregaDNI.Visible = True
        dtpFecEntregaDNI.Visible = True
        dtpFecEntregaDNI.Value = Date
    Else
        lblEntregaDNI.Visible = False
        dtpFecEntregaDNI.Visible = False
        dtpFecEntregaDNI = ""
    End If
End Sub

Private Sub chkEvaluacionPsico_Click()
    If chkEvaluacionPsico.Value = 1 Then
        lblEntregaEP.Visible = True
        dtpFecEntregaEP.Visible = True
        dtpFecEntregaEP.Value = Date
    Else
        lblEntregaEP.Visible = False
        dtpFecEntregaEP.Visible = False
        dtpFecEntregaEP = ""
    End If
End Sub

Private Sub chkFormato_Click()
    If chkFormato.Value = 1 Then
        lblEntregaFOR.Visible = True
        dtpFecEntregaFOR.Visible = True
        dtpFecEntregaFOR.Value = Date
    Else
        lblEntregaFOR.Visible = False
        dtpFecEntregaFOR.Visible = False
        dtpFecEntregaFOR = ""
    End If
End Sub

Private Sub chkLegajo_Click()
    If chkLegajo.Value = 1 Then
        dtpFecEntregaLEG.Visible = True
        dtpFecEntregaLEG = Date
    Else
        dtpFecEntregaLEG.Visible = False
        dtpFecEntregaLEG = ""
    End If
End Sub

Private Sub chkRecibo_Click()
    If chkRecibo.Value = 1 Then
        lblEntregaRecibo.Visible = True
        dtpFecEntregaRecibo.Visible = True
        dtpFecEntregaRecibo.Value = Date
    Else
        lblEntregaRecibo.Visible = False
        dtpFecEntregaRecibo.Visible = False
        dtpFecEntregaRecibo = ""
    End If
End Sub

Private Sub chkDigitalizado_Click()
    If chkDigitalizado.Value = 1 Then
        dtpFecEntregaDIG.Visible = True
        dtpFecEntregaDIG.Value = Date
    Else
        dtpFecEntregaDIG.Visible = False
        dtpFecEntregaDIG = ""
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "GRABAR"
        Call Grabar
        stipo = "V"
        Call Mostrar
        CheckTodas.Value = 0
        ChkTodos.Value = 0
        
    Case "IMPRIMIR"
        Call Imprimir
        
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub FunctButtX_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "BUSCAR"
        stipo = "V"
        Call Seleccionados
        Call Mostrar
    End Select
End Sub

Sub Mostrar()
    Dim strSQL As String
    Dim sEstado As String
    
    On Error GoTo Fin
        sEstado = ""
        
        If optPendiente.Value = True Then
            sEstado = "P"
        End If
        
        If optEntregado.Value = True Then
            sEstado = "E"
        End If
        
        strSQL = "RH_MANTENIMIENTO_DOCUMENTARIO '" & sopcion & "','" & stipo & "','" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & dtpFechaIni.Value & "','" & dtpFechaFin.Value & "','" & sCesados & "','" & sSedes & "','" & sEstado & "'"
        Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
        
        GridEX1.SetFocus
        GridEX1.Columns("Codigo").Width = 800
        GridEX1.Columns("Nombre").Width = 3100
        GridEX1.Columns("Fec_Ingreso").Width = 1000
        GridEX1.Columns("Tip_Trabajador").Visible = False
        GridEX1.Columns("Cod_Trabajador").Visible = False
        GridEX1.Columns("Cod_Usuario").Visible = False
        
        If GridEX1.RowCount > 0 Then
            CheckTodas.Enabled = True
            ChkTodos.Enabled = True
            FraFijos.Enabled = True
            FraVariables.Enabled = True
        End If
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Grabar()
    Dim strSQL As String
    On Error GoTo Fin
    
    If GridEX1.RowCount = 0 Then Exit Sub
    
    If chkLegajo.Value = 0 Then
        If MsgBox("¿Desea Grabar Legajo Pendiente?", vbYesNo + vbInformation, Me.Caption) = vbNo Then
            Exit Sub
        End If
    End If
    
    If ExisteCampo("Tip_Trabajador + Cod_Trabajador", "RH_CONTROL_DOCUMENTARIO_TRABAJADOR", GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index), cCONNECT) = True Then
        stipo = "U"
    Else
        stipo = "I"
    End If
    
    strSQL = "RH_MANTENIMIENTO_DOCUMENTARIO '" & sopcion & "','" & stipo & "','" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & "','" & dtpFechaIni.Value & "','" & dtpFechaFin.Value & "','" & sCesados & "', '" & sSedes & "', '', " & _
    "'" & IIf(chkFicha.Value = 1, "S", "N") & "', '" & IIf(chkSolicitud.Value = 1, "S", "N") & "', '" & IIf(chkDeclaracion.Value = 1, "S", "N") & "', " & _
    "'" & IIf(chkPension.Value = 1, "S", "N") & "', '" & IIf(chkBoletin.Value = 1, "S", "N") & "', '" & IIf(chkSeguridad.Value = 1, "S", "N") & "', " & _
    "'" & IIf(chkComunicado.Value = 1, "S", "N") & "', '" & IIf(chkRit.Value = 1, "S", "N") & "', " & _
    "'" & IIf(chkCV.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaCV.Value), "NULL", "'" & Me.dtpFecEntregaCV.Value & "'") & ", " & _
    "'" & IIf(chkDni.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaDNI.Value), "NULL", "'" & Me.dtpFecEntregaDNI.Value & "'") & ", " & _
    "'" & IIf(chkRecibo.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaRecibo.Value), "NULL", "'" & Me.dtpFecEntregaRecibo.Value & "'") & ", " & _
    "'" & IIf(chkFormato.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaFOR.Value), "NULL", "'" & Me.dtpFecEntregaFOR.Value & "'") & ", " & _
    "'" & IIf(chkAntecedentes.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaAP.Value), "NULL", "'" & Me.dtpFecEntregaAP.Value & "'") & ", " & _
    "'" & IIf(chkContrato.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaCO.Value), "NULL", "'" & Me.dtpFecEntregaCO.Value & "'") & ", " & _
    "'" & IIf(chkEvaluacionPsico.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaEP.Value), "NULL", "'" & Me.dtpFecEntregaEP.Value & "'") & ", " & _
    "'" & IIf(chkLegajo.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaLEG.Value), "NULL", "'" & Me.dtpFecEntregaLEG.Value & "'") & ", " & _
    "'" & IIf(chkDigitalizado.Value = 1, "S", "N") & "', " & IIf(IsNull(Me.dtpFecEntregaDIG.Value), "NULL", "'" & Me.dtpFecEntregaDIG.Value & "'") & ",'" & vusu & "'"
    
    Call ExecuteSQL(cCONNECT, strSQL)
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Imprimir()
    On Error GoTo hand
    Dim oo As Object
    Dim Ruta As String

    If GridEX1.RowCount = 0 Then Exit Sub
    
    Ruta = App.Path & "\Rpt_Listado_Control_Legajos.xlt"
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

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    On Error GoTo SALTO_ERROR
    
    If GridEX1.RowCount = 0 Then Exit Sub
    With GridEX1
        lblNombre.Caption = GridEX1.Value(GridEX1.Columns("Nombre").Index)
        chkFicha.Value = IIf(GridEX1.Value(GridEX1.Columns("Ficha_Evaluacion").Index) = "S", 1, 0)
        chkSolicitud.Value = IIf(GridEX1.Value(GridEX1.Columns("Solicitud_Empleo").Index) = "S", 1, 0)
        chkDeclaracion.Value = IIf(GridEX1.Value(GridEX1.Columns("Declaracion_Jurada").Index) = "S", 1, 0)
        chkPension.Value = IIf(GridEX1.Value(GridEX1.Columns("Sistema_Pension").Index) = "S", 1, 0)
        chkBoletin.Value = IIf(GridEX1.Value(GridEX1.Columns("Boletin_Informativo").Index) = "S", 1, 0)
        chkSeguridad.Value = IIf(GridEX1.Value(GridEX1.Columns("Seguridad_Salud").Index) = "S", 1, 0)
        chkComunicado.Value = IIf(GridEX1.Value(GridEX1.Columns("Comunicado").Index) = "S", 1, 0)
        chkRit.Value = IIf(GridEX1.Value(GridEX1.Columns("Rit").Index) = "S", 1, 0)
        chkCV.Value = IIf(GridEX1.Value(GridEX1.Columns("CV").Index) = "S", 1, 0)
        chkDni.Value = IIf(GridEX1.Value(GridEX1.Columns("DNI").Index) = "S", 1, 0)
        chkRecibo.Value = IIf(GridEX1.Value(GridEX1.Columns("Recibo").Index) = "S", 1, 0)
        chkFormato.Value = IIf(GridEX1.Value(GridEX1.Columns("Formato").Index) = "S", 1, 0)
        chkAntecedentes.Value = IIf(GridEX1.Value(GridEX1.Columns("Antecedentes").Index) = "S", 1, 0)
        chkContrato.Value = IIf(GridEX1.Value(GridEX1.Columns("Contrato").Index) = "S", 1, 0)
        chkEvaluacionPsico.Value = IIf(GridEX1.Value(GridEX1.Columns("Evaluacion_Psicologica").Index) = "S", 1, 0)
        chkLegajo.Value = IIf(GridEX1.Value(GridEX1.Columns("Legajo").Index) = "S", 1, 0)
        chkDigitalizado.Value = IIf(GridEX1.Value(GridEX1.Columns("Digital").Index) = "S", 1, 0)
        
        dtpFecEntregaCV.Value = GridEX1.Value(GridEX1.Columns("Fecha_CV").Index)
        dtpFecEntregaDNI.Value = GridEX1.Value(GridEX1.Columns("Fecha_DNI").Index)
        dtpFecEntregaRecibo.Value = GridEX1.Value(GridEX1.Columns("Fecha_Recibo").Index)
        dtpFecEntregaFOR.Value = GridEX1.Value(GridEX1.Columns("Fecha_Formato").Index)
        dtpFecEntregaAP.Value = GridEX1.Value(GridEX1.Columns("Fecha_Antecedentes").Index)
        dtpFecEntregaCO.Value = GridEX1.Value(GridEX1.Columns("Fecha_Contrato").Index)
        dtpFecEntregaEP.Value = GridEX1.Value(GridEX1.Columns("Fecha_Evaluacion_Psicologica").Index)
        dtpFecEntregaLEG.Value = GridEX1.Value(GridEX1.Columns("Fecha_Entrega_Legajo").Index)
        dtpFecEntregaDIG.Value = GridEX1.Value(GridEX1.Columns("Fecha_Entrega_Digital").Index)
    End With
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub Option1_Click()
    sopcion = "1"
    TxtTip_Trabajador = ""
    TxtCod_Trabajador = ""
    TxtNom_Trabajador = ""
    TxtTip_Trabajador.Enabled = False
    TxtCod_Trabajador.Enabled = False
    TxtNom_Trabajador.Enabled = False
    Txt_Tipo.SetFocus
End Sub

Private Sub Option2_Click()
    sopcion = "2"
    TxtTip_Trabajador.Enabled = True
    TxtCod_Trabajador.Enabled = True
    TxtNom_Trabajador.Enabled = True
    Txt_Tipo.Text = ""
    Txt_Planilla.Text = ""
    TxtTip_Trabajador.SetFocus
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If Txtcod_Fabrica.Text <> "" Then
            Txt_Tipo.SetFocus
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

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.TxtTip_Trabajador.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR3(2)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR3(1)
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

Private Sub cmdCerrar_Click()
    GridEX2.Visible = False
    cmdCerrar.Visible = False
End Sub

Private Sub cmdSedes_Click()
    GridEX2.Visible = True
    cmdCerrar.Visible = True
    Sedes_Grilla
End Sub

Sub Sedes_Grilla()
Dim SSQL As String
On Error GoTo hand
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
            .Columns("Descripcion").Width = 2500
    End With
    With GridEX2.Columns("Sel")
      .TextAlignment = jgexAlignCenter
      .ColumnType = jgexCheckBox
      .EditType = jgexEditCheckBox
      .Width = 500
    End With
End Sub

Sub Seleccionados()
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
