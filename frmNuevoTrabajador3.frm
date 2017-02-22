VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmNuevoTrabajador 
   Caption         =   "Datos del Trabajador"
   ClientHeight    =   10770
   ClientLeft      =   270
   ClientTop       =   330
   ClientWidth     =   13950
   LinkTopic       =   "Form1"
   ScaleHeight     =   10770
   ScaleWidth      =   13950
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox FrmMsgNoDeseado 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2970
      Left            =   4320
      ScaleHeight     =   2940
      ScaleWidth      =   5595
      TabIndex        =   231
      Top             =   6720
      Visible         =   0   'False
      Width           =   5625
      Begin VB.PictureBox Frm1 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2600
         Left            =   -10
         ScaleHeight     =   2565
         ScaleWidth      =   5265
         TabIndex        =   232
         Top             =   -10
         Width           =   5300
         Begin VB.CommandButton CmdMsgNoDeseado 
            Caption         =   "&Cerrar"
            Height          =   310
            Left            =   3960
            TabIndex        =   233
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
            TabIndex        =   237
            Top             =   55
            Width           =   5250
         End
         Begin VB.Image Image1 
            Height          =   1260
            Left            =   240
            Picture         =   "frmNuevoTrabajador3.frx":0000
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
            TabIndex        =   236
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
            TabIndex        =   235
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
            TabIndex        =   234
            Top             =   2340
            Width           =   3735
         End
      End
   End
   Begin VB.Frame B 
      Height          =   10755
      Left            =   0
      TabIndex        =   105
      Top             =   -30
      Width           =   13875
      Begin VB.Frame Frame29 
         Caption         =   "&Z"
         Height          =   555
         Left            =   8175
         TabIndex        =   238
         Top             =   10095
         Width           =   3120
         Begin VB.TextBox TxtCod_Planta 
            Height          =   285
            Left            =   645
            TabIndex        =   240
            Top             =   180
            Width           =   375
         End
         Begin VB.TextBox TxtDes_Planta 
            Height          =   285
            Left            =   1035
            TabIndex        =   239
            Top             =   180
            Width           =   1980
         End
         Begin VB.Label Label67 
            Caption         =   "Planta"
            Height          =   255
            Left            =   105
            TabIndex        =   241
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame28 
         Caption         =   "CAP"
         Height          =   495
         Left            =   120
         TabIndex        =   224
         Top             =   9650
         Width           =   8010
         Begin VB.TextBox txtDesPuesto 
            Height          =   285
            Left            =   10050
            TabIndex        =   230
            Top             =   165
            Visible         =   0   'False
            Width           =   3490
         End
         Begin VB.TextBox txtCodPuesto 
            Height          =   285
            Left            =   9280
            MaxLength       =   4
            TabIndex        =   229
            Top             =   165
            Visible         =   0   'False
            Width           =   750
         End
         Begin VB.TextBox txtDesArea 
            Height          =   285
            Left            =   2670
            TabIndex        =   226
            Top             =   165
            Width           =   5205
         End
         Begin VB.TextBox txtCodArea 
            Height          =   285
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   225
            Top             =   165
            Width           =   855
         End
         Begin VB.Label Label66 
            AutoSize        =   -1  'True
            Caption         =   "Puesto"
            Height          =   195
            Left            =   8160
            TabIndex        =   228
            Top             =   195
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label65 
            AutoSize        =   -1  'True
            Caption         =   "Area"
            Height          =   195
            Left            =   150
            TabIndex        =   227
            Top             =   195
            Width           =   330
         End
      End
      Begin VB.Frame fraReingreso 
         Caption         =   "Mensajes de Validacion de Reingreso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4305
         Left            =   6240
         TabIndex        =   183
         Top             =   4230
         Visible         =   0   'False
         Width           =   7305
         Begin VB.CommandButton cmdCerrar 
            Caption         =   "&Cerrar"
            Height          =   405
            Left            =   6300
            TabIndex        =   184
            Top             =   3780
            Width           =   885
         End
         Begin VB.ListBox lstMensajes 
            Height          =   3375
            ItemData        =   "frmNuevoTrabajador3.frx":652F2
            Left            =   120
            List            =   "frmNuevoTrabajador3.frx":652F4
            TabIndex        =   185
            Top             =   270
            Width           =   7035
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
            Height          =   345
            Left            =   120
            TabIndex        =   186
            Top             =   3780
            Width           =   5805
         End
      End
      Begin VB.Frame fraRequerimiento 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   180
         TabIndex        =   217
         Top             =   10125
         Width           =   7965
         Begin VB.TextBox txtSecuencia 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3810
            TabIndex        =   221
            Top             =   150
            Width           =   495
         End
         Begin VB.CommandButton cmdRequerimientosPorCubrir 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Ver Requerimientos por cubrir....."
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   4410
            Style           =   1  'Graphical
            TabIndex        =   220
            Top             =   148
            Width           =   3390
         End
         Begin VB.TextBox txtNumRequerimiento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2820
            TabIndex        =   218
            Top             =   150
            Width           =   765
         End
         Begin VB.Label Label61 
            AutoSize        =   -1  'True
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   3630
            TabIndex        =   222
            Top             =   105
            Width           =   135
         End
         Begin VB.Label Label58 
            AutoSize        =   -1  'True
            Caption         =   "Cubre el Requerimiento Nª"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   219
            Top             =   195
            Width           =   2595
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "&Z"
         Height          =   525
         Left            =   10950
         TabIndex        =   214
         Top             =   8085
         Width           =   2805
         Begin VB.TextBox txtMontoCreVtaSaldo 
            Height          =   285
            Left            =   1890
            TabIndex        =   215
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Monto Credito Vta Saldo"
            Height          =   195
            Left            =   120
            TabIndex        =   216
            Top             =   240
            Width           =   1725
         End
      End
      Begin VB.Frame Frame20 
         Caption         =   "&P"
         Height          =   495
         Left            =   8220
         TabIndex        =   210
         Top             =   7575
         Width           =   5535
         Begin VB.TextBox txtCodDistritoMuni 
            Height          =   285
            Left            =   1590
            TabIndex        =   212
            Top             =   150
            Width           =   735
         End
         Begin VB.TextBox txtDesDistritoMuni 
            Height          =   285
            Left            =   2340
            TabIndex        =   211
            Top             =   150
            Width           =   3105
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Muni Ins Part Naci"
            Height          =   195
            Left            =   120
            TabIndex        =   213
            Top             =   195
            Width           =   1305
         End
      End
      Begin VB.Frame frmSctrSalud 
         Height          =   495
         Left            =   3120
         TabIndex        =   130
         Top             =   6090
         Width           =   4995
         Begin VB.TextBox txtCodSctrSalud 
            Height          =   285
            Left            =   1320
            TabIndex        =   65
            Top             =   150
            Width           =   375
         End
         Begin VB.TextBox txtDesSctrSalud 
            Height          =   285
            Left            =   1710
            TabIndex        =   66
            Top             =   150
            Width           =   3195
         End
         Begin VB.Label lblEsSalud 
            AutoSize        =   -1  'True
            Caption         =   "SCTR Salud"
            Height          =   195
            Left            =   60
            TabIndex        =   131
            Top             =   195
            Width           =   885
         End
      End
      Begin VB.TextBox txtCodTrabajador 
         Height          =   285
         Left            =   9660
         MaxLength       =   4
         TabIndex        =   181
         Top             =   180
         Width           =   1455
      End
      Begin VB.Frame Frame27 
         Caption         =   "&L"
         Height          =   495
         Left            =   150
         TabIndex        =   177
         Top             =   9105
         Width           =   7965
         Begin VB.TextBox txtCodEstablecimiento 
            Height          =   285
            Left            =   1800
            TabIndex        =   179
            Top             =   165
            Width           =   375
         End
         Begin VB.TextBox txtEstablecimiento 
            Height          =   285
            Left            =   2190
            TabIndex        =   178
            Top             =   165
            Width           =   5685
         End
         Begin VB.Label Label62 
            AutoSize        =   -1  'True
            Caption         =   "Establecimiento"
            Height          =   195
            Left            =   150
            TabIndex        =   180
            Top             =   195
            Width           =   1110
         End
      End
      Begin VB.Frame famLineaDeProduccion 
         Caption         =   "Linea de Producción"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   10920
         TabIndex        =   171
         Top             =   6090
         Width           =   2835
         Begin VB.TextBox txtCodSector 
            Height          =   285
            Left            =   690
            TabIndex        =   174
            Top             =   270
            Width           =   525
         End
         Begin VB.TextBox txtCodLinea 
            Height          =   285
            Left            =   1980
            TabIndex        =   173
            Top             =   270
            Width           =   735
         End
         Begin VB.TextBox txtDescripcionLinea 
            BackColor       =   &H00F3F3F3&
            Height          =   285
            Left            =   90
            TabIndex        =   172
            Top             =   615
            Width           =   2655
         End
         Begin VB.Label Label60 
            AutoSize        =   -1  'True
            Caption         =   "Sector"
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
            Left            =   90
            TabIndex        =   176
            Top             =   315
            Width           =   570
         End
         Begin VB.Label Label59 
            AutoSize        =   -1  'True
            Caption         =   "Linea"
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
            Left            =   1470
            TabIndex        =   175
            Top             =   315
            Width           =   480
         End
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Salir"
         Height          =   495
         Left            =   12540
         TabIndex        =   100
         Top             =   10165
         Width           =   1200
      End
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
         Height          =   285
         Left            =   5640
         TabIndex        =   2
         Top             =   180
         Width           =   555
      End
      Begin VB.TextBox Txt_DesPs 
         Height          =   285
         Left            =   6210
         TabIndex        =   3
         Top             =   180
         Width           =   2115
      End
      Begin VB.TextBox Txt_Numero 
         Height          =   285
         Left            =   4200
         TabIndex        =   11
         Top             =   780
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
      Begin VB.TextBox Txt_Autogenerado 
         Height          =   285
         Left            =   1440
         TabIndex        =   24
         Top             =   2145
         Width           =   3165
      End
      Begin VB.CheckBox Chk_Familia 
         Caption         =   "Asig. Familiar"
         Height          =   195
         Left            =   4740
         TabIndex        =   25
         Top             =   2190
         Width           =   1215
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
      Begin VB.Frame Frame6 
         Caption         =   "&G"
         Height          =   495
         Left            =   150
         TabIndex        =   75
         Top             =   7080
         Width           =   2955
         Begin VB.OptionButton optTrabajadorPensionista 
            Caption         =   "Si"
            Height          =   195
            Left            =   1830
            TabIndex        =   76
            Top             =   210
            Width           =   435
         End
         Begin VB.OptionButton optNoTrabajadorPensionista 
            Caption         =   "No"
            Height          =   195
            Left            =   2310
            TabIndex        =   77
            Top             =   210
            Width           =   525
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador-Pensionista "
            Height          =   195
            Left            =   120
            TabIndex        =   146
            Top             =   210
            Width           =   1665
         End
      End
      Begin VB.Frame frmTipoPension 
         Height          =   495
         Left            =   3120
         TabIndex        =   144
         Top             =   7080
         Width           =   4995
         Begin VB.TextBox txtDesTipoPension 
            Height          =   285
            Left            =   1710
            TabIndex        =   79
            Top             =   150
            Width           =   3195
         End
         Begin VB.TextBox txtCodTipoPension 
            Height          =   285
            Left            =   1320
            TabIndex        =   78
            Top             =   150
            Width           =   375
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Pensión"
            Height          =   195
            Left            =   30
            TabIndex        =   145
            Top             =   195
            Width           =   1155
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "&H"
         Height          =   495
         Left            =   150
         TabIndex        =   82
         Top             =   7575
         Width           =   2955
         Begin VB.OptionButton optNoAfiliadoEps 
            Caption         =   "No"
            Height          =   195
            Left            =   2310
            TabIndex        =   84
            Top             =   180
            Width           =   525
         End
         Begin VB.OptionButton optAfiliadoEps 
            Caption         =   "Si"
            Height          =   195
            Left            =   1830
            TabIndex        =   83
            Top             =   180
            Width           =   435
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            Caption         =   "Es Afiliado EPS"
            Height          =   195
            Left            =   150
            TabIndex        =   143
            Top             =   180
            Width           =   1095
         End
      End
      Begin VB.Frame frmSituacionEps 
         Height          =   495
         Left            =   3120
         TabIndex        =   141
         Top             =   7575
         Width           =   4995
         Begin VB.TextBox txtCodSituacionEps 
            Height          =   285
            Left            =   1320
            TabIndex        =   85
            Top             =   150
            Width           =   375
         End
         Begin VB.TextBox txtDesSituacionEps 
            Height          =   285
            Left            =   1710
            TabIndex        =   86
            Top             =   150
            Width           =   3195
         End
         Begin VB.Label lblSituacion 
            AutoSize        =   -1  'True
            Caption         =   "Situación EPS"
            Height          =   195
            Left            =   60
            TabIndex        =   142
            Top             =   195
            Width           =   1020
         End
      End
      Begin VB.Frame frmEps 
         Height          =   525
         Left            =   150
         TabIndex        =   138
         Top             =   8085
         Width           =   7965
         Begin VB.TextBox txtCodEps 
            Height          =   285
            Left            =   1800
            TabIndex        =   87
            Top             =   180
            Width           =   375
         End
         Begin VB.TextBox txtDesEps 
            Height          =   285
            Left            =   2190
            TabIndex        =   88
            Top             =   180
            Width           =   5685
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            Caption         =   "EPS"
            Height          =   195
            Left            =   120
            TabIndex        =   139
            Top             =   225
            Width           =   315
         End
      End
      Begin VB.Frame frmRegimenPensionario 
         Height          =   495
         Left            =   8220
         TabIndex        =   136
         Top             =   7080
         Width           =   5535
         Begin VB.TextBox txtCodRegPensi 
            Height          =   285
            Left            =   1590
            TabIndex        =   80
            Top             =   150
            Width           =   375
         End
         Begin VB.TextBox txtDesRegPensi 
            Height          =   285
            Left            =   1980
            TabIndex        =   81
            Top             =   150
            Width           =   3465
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            Caption         =   "Reg Pensionario"
            Height          =   195
            Left            =   120
            TabIndex        =   137
            Top             =   195
            Width           =   1170
         End
      End
      Begin VB.Frame Frame14 
         Height          =   525
         Left            =   8220
         TabIndex        =   97
         Top             =   8595
         Width           =   5535
         Begin VB.TextBox txtCodNacionalidad 
            Height          =   285
            Left            =   1200
            TabIndex        =   98
            Top             =   180
            Width           =   375
         End
         Begin VB.TextBox txtDesNacionalidad 
            Height          =   285
            Left            =   1590
            TabIndex        =   99
            Top             =   180
            Width           =   3855
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            Caption         =   "Nacionalidad"
            Height          =   195
            Left            =   120
            TabIndex        =   134
            Top             =   240
            Width           =   930
         End
      End
      Begin VB.Frame Frame15 
         Caption         =   "&I"
         Height          =   525
         Left            =   8220
         TabIndex        =   94
         Top             =   8085
         Width           =   2715
         Begin VB.OptionButton optNoDiscapasitado 
            Caption         =   "No"
            Height          =   195
            Left            =   2130
            TabIndex        =   96
            Top             =   225
            Width           =   525
         End
         Begin VB.OptionButton optSiDiscapasitado 
            Caption         =   "Si"
            Height          =   195
            Left            =   1650
            TabIndex        =   95
            Top             =   225
            Width           =   435
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            Caption         =   "DISCAPACITADO"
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
            Left            =   150
            TabIndex        =   133
            Top             =   210
            Width           =   1500
         End
      End
      Begin VB.Frame Frame16 
         Caption         =   "&M"
         Height          =   495
         Left            =   8220
         TabIndex        =   92
         Top             =   9105
         Width           =   5535
         Begin VB.TextBox txtEmail 
            Height          =   285
            Left            =   1200
            TabIndex        =   93
            Top             =   150
            Width           =   4245
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            Caption         =   "Email"
            Height          =   195
            Left            =   120
            TabIndex        =   132
            Top             =   195
            Width           =   375
         End
      End
      Begin VB.Frame Frame19 
         Caption         =   "&C"
         Height          =   495
         Left            =   150
         TabIndex        =   62
         Top             =   6090
         Width           =   2955
         Begin VB.OptionButton optNoSctrSalud 
            Caption         =   "No"
            Height          =   195
            Left            =   2340
            TabIndex        =   64
            Top             =   210
            Width           =   555
         End
         Begin VB.OptionButton optSiSctrSalud 
            Caption         =   "Si"
            Height          =   195
            Left            =   1860
            TabIndex        =   63
            Top             =   210
            Width           =   435
         End
         Begin VB.Label Label35 
            AutoSize        =   -1  'True
            Caption         =   "SCTR Salud"
            Height          =   195
            Left            =   120
            TabIndex        =   129
            Top             =   210
            Width           =   885
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "&D"
         Height          =   495
         Left            =   8220
         TabIndex        =   67
         Top             =   6090
         Width           =   2655
         Begin VB.OptionButton optEsSaludVida 
            Caption         =   "Si"
            Height          =   195
            Left            =   1620
            TabIndex        =   68
            Top             =   240
            Width           =   435
         End
         Begin VB.OptionButton optNoEsSaludVida 
            Caption         =   "No"
            Height          =   195
            Left            =   2070
            TabIndex        =   69
            Top             =   240
            Width           =   525
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            Caption         =   "ESSALUD VIDA"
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
            TabIndex        =   128
            Top             =   240
            Width           =   1365
         End
      End
      Begin VB.Frame frmSctrPension 
         Height          =   495
         Left            =   3120
         TabIndex        =   126
         Top             =   6585
         Width           =   4995
         Begin VB.TextBox txtDesSctrPension 
            Height          =   285
            Left            =   1710
            TabIndex        =   74
            Top             =   150
            Width           =   3195
         End
         Begin VB.TextBox txtCodSctrPension 
            Height          =   285
            Left            =   1320
            TabIndex        =   73
            Top             =   150
            Width           =   375
         End
         Begin VB.Label lblSctrPension 
            AutoSize        =   -1  'True
            Caption         =   "SCTR Pensión"
            Height          =   195
            Left            =   60
            TabIndex        =   127
            Top             =   195
            Width           =   1050
         End
      End
      Begin VB.Frame Frame17 
         Caption         =   "&Q"
         Height          =   525
         Left            =   8220
         TabIndex        =   55
         Top             =   5085
         Width           =   5535
         Begin VB.TextBox txtDesTipoRemuneracion 
            Height          =   285
            Left            =   1980
            TabIndex        =   57
            Top             =   180
            Width           =   3435
         End
         Begin VB.TextBox txtCodTipoRemuneracion 
            Height          =   285
            Left            =   1590
            TabIndex        =   56
            Top             =   180
            Width           =   375
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Remuneración"
            Height          =   195
            Left            =   120
            TabIndex        =   118
            Top             =   225
            Width           =   1395
         End
      End
      Begin VB.Frame Frame18 
         Caption         =   "&F"
         Height          =   495
         Left            =   8220
         TabIndex        =   114
         Top             =   6585
         Width           =   2655
         Begin VB.OptionButton optSiSindicalizado 
            Caption         =   "Si"
            Height          =   195
            Left            =   1590
            TabIndex        =   116
            Top             =   180
            Width           =   435
         End
         Begin VB.OptionButton optNoSindicalizado 
            Caption         =   "No"
            Height          =   195
            Left            =   2040
            TabIndex        =   115
            Top             =   180
            Width           =   525
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "SINDICALIZADO"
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
            TabIndex        =   117
            Top             =   180
            Width           =   1440
         End
      End
      Begin VB.Frame Frame21 
         Caption         =   "&N"
         Height          =   495
         Left            =   6150
         TabIndex        =   18
         Top             =   1110
         Width           =   7605
         Begin VB.CommandButton cmdFichaPersonal 
            Caption         =   "..."
            Height          =   285
            Left            =   6960
            TabIndex        =   243
            Tag             =   "..."
            ToolTipText     =   "Estudios Realizados"
            Top             =   150
            Width           =   465
         End
         Begin VB.TextBox txtCodNivelEducativo 
            Height          =   285
            Left            =   1290
            TabIndex        =   19
            Top             =   150
            Width           =   375
         End
         Begin VB.TextBox txtDesNivelEducativo 
            Height          =   285
            Left            =   1680
            TabIndex        =   20
            Top             =   150
            Width           =   5235
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Nivel Educativo"
            Height          =   195
            Left            =   120
            TabIndex        =   113
            Top             =   195
            Width           =   1125
         End
      End
      Begin VB.Frame Frame22 
         Caption         =   "&O"
         Height          =   495
         Left            =   6150
         TabIndex        =   21
         Top             =   1575
         Width           =   7605
         Begin VB.TextBox txtDesModalidadContrato 
            Height          =   285
            Left            =   1680
            TabIndex        =   23
            Top             =   150
            Width           =   3075
         End
         Begin VB.TextBox txtCodModalidadContrato 
            Height          =   285
            Left            =   1290
            TabIndex        =   22
            Top             =   150
            Width           =   375
         End
         Begin MSComCtl2.DTPicker dtpFec_Termino_Contrato 
            Height          =   285
            Left            =   6060
            TabIndex        =   187
            Top             =   150
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   133365763
            CurrentDate     =   39633
         End
         Begin VB.Label Label64 
            AutoSize        =   -1  'True
            Caption         =   "Fec.Fin Contrato"
            Height          =   195
            Left            =   4830
            TabIndex        =   188
            Top             =   195
            Width           =   1170
         End
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            Caption         =   "Mod.Contrato"
            Height          =   195
            Left            =   120
            TabIndex        =   112
            Top             =   195
            Width           =   960
         End
      End
      Begin VB.Frame Frame24 
         Caption         =   "&S"
         Height          =   495
         Left            =   150
         TabIndex        =   12
         Top             =   1500
         Width           =   5835
         Begin VB.TextBox Txt_centro 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1290
            Locked          =   -1  'True
            TabIndex        =   189
            Top             =   155
            Width           =   465
         End
         Begin VB.TextBox Txt_Descosto 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1770
            Locked          =   -1  'True
            TabIndex        =   13
            Top             =   155
            Width           =   3945
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Centro Costo"
            Height          =   195
            Left            =   120
            TabIndex        =   190
            Top             =   200
            Width           =   915
         End
      End
      Begin VB.Frame Frame25 
         Caption         =   "&U"
         Height          =   495
         Left            =   6150
         TabIndex        =   26
         Top             =   2070
         Width           =   4755
         Begin VB.TextBox txtTeleEmerg 
            Height          =   285
            Left            =   3720
            TabIndex        =   29
            Top             =   160
            Width           =   945
         End
         Begin VB.TextBox txtTeleCel 
            Height          =   285
            Left            =   2130
            TabIndex        =   28
            Top             =   160
            Width           =   945
         End
         Begin VB.TextBox txtTeleFijo 
            Height          =   285
            Left            =   750
            TabIndex        =   27
            Top             =   165
            Width           =   945
         End
         Begin VB.Label Label51 
            AutoSize        =   -1  'True
            Caption         =   "Emerg"
            Height          =   195
            Left            =   3210
            TabIndex        =   109
            Top             =   210
            Width           =   450
         End
         Begin VB.Label Label48 
            AutoSize        =   -1  'True
            Caption         =   "Tel. Fijo"
            Height          =   195
            Left            =   120
            TabIndex        =   108
            Top             =   210
            Width           =   555
         End
         Begin VB.Label Label50 
            AutoSize        =   -1  'True
            Caption         =   "Cel"
            Height          =   195
            Left            =   1830
            TabIndex        =   107
            Top             =   210
            Width           =   225
         End
      End
      Begin VB.Frame Frame26 
         Caption         =   "&V"
         Height          =   495
         Left            =   10920
         TabIndex        =   30
         Top             =   2070
         Width           =   2835
         Begin VB.TextBox txtDesEstadoCivil 
            Height          =   285
            Left            =   1170
            TabIndex        =   32
            Top             =   160
            Width           =   1545
         End
         Begin VB.TextBox txtCodEstadoCivil 
            Height          =   285
            Left            =   780
            TabIndex        =   31
            Top             =   160
            Width           =   375
         End
         Begin VB.Label Label49 
            AutoSize        =   -1  'True
            Caption         =   "Est. Civil"
            Height          =   195
            Left            =   90
            TabIndex        =   106
            Top             =   210
            Width           =   600
         End
      End
      Begin MSComCtl2.DTPicker dtpFechaNacimiento 
         Height          =   315
         Left            =   6900
         TabIndex        =   15
         Top             =   795
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   133365761
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFechaIngreso 
         Height          =   315
         Left            =   9660
         TabIndex        =   16
         Top             =   795
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   133365761
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFechaCese 
         Height          =   315
         Left            =   12090
         TabIndex        =   17
         Top             =   795
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         CheckBox        =   -1  'True
         Format          =   133365761
         CurrentDate     =   38785
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   11280
         TabIndex        =   104
         Top             =   10150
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
      Begin VB.Frame Frame13 
         Caption         =   "&E"
         Height          =   495
         Left            =   150
         TabIndex        =   70
         Top             =   6585
         Width           =   2955
         Begin VB.OptionButton optSiSCTRPension 
            Caption         =   "Si"
            Height          =   195
            Left            =   1830
            TabIndex        =   71
            Top             =   210
            Width           =   435
         End
         Begin VB.OptionButton optNoSCTRPension 
            Caption         =   "No"
            Height          =   195
            Left            =   2310
            TabIndex        =   72
            Top             =   210
            Width           =   525
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            Caption         =   "SCTR Pensión"
            Height          =   195
            Left            =   120
            TabIndex        =   135
            Top             =   210
            Width           =   1050
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "&R"
         Height          =   495
         Left            =   8160
         TabIndex        =   14
         Top             =   9600
         Width           =   5595
         Begin VB.CommandButton cmdBuscarCargo 
            Caption         =   "..."
            Height          =   270
            Left            =   5160
            TabIndex        =   103
            Tag             =   "..."
            Top             =   120
            Width           =   300
         End
         Begin VB.TextBox Txt_Cargo 
            Height          =   285
            Left            =   1200
            TabIndex        =   102
            Top             =   165
            Width           =   3885
         End
         Begin VB.TextBox Txt_Codcargo 
            Height          =   285
            Left            =   720
            TabIndex        =   101
            Top             =   165
            Width           =   465
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Cargo"
            Height          =   195
            Left            =   120
            TabIndex        =   110
            Top             =   210
            Width           =   420
         End
      End
      Begin VB.Frame Frame23 
         Caption         =   "&X"
         Height          =   1185
         Left            =   150
         TabIndex        =   33
         Top             =   2550
         Width           =   13605
         Begin VB.TextBox txtNumeroVia 
            Height          =   285
            Left            =   10170
            MaxLength       =   4
            TabIndex        =   201
            Top             =   220
            Width           =   1215
         End
         Begin VB.TextBox txtDesDistritoDomicilio 
            Height          =   285
            Left            =   2010
            TabIndex        =   200
            Top             =   825
            Width           =   3525
         End
         Begin VB.TextBox txtCodDistritoDomicilio 
            Height          =   285
            Left            =   1260
            TabIndex        =   199
            Top             =   825
            Width           =   735
         End
         Begin VB.TextBox txtReferencia 
            Height          =   285
            Left            =   10170
            MaxLength       =   40
            TabIndex        =   198
            Top             =   525
            Width           =   3345
         End
         Begin VB.TextBox txtNombreZona 
            Height          =   285
            Left            =   5640
            MaxLength       =   20
            TabIndex        =   197
            Top             =   525
            Width           =   3255
         End
         Begin VB.TextBox txtDesTipoZona 
            Height          =   285
            Left            =   1650
            TabIndex        =   196
            Top             =   525
            Width           =   2055
         End
         Begin VB.TextBox txtCodTipoZona 
            Height          =   285
            Left            =   1260
            TabIndex        =   195
            Top             =   525
            Width           =   375
         End
         Begin VB.TextBox txtInterior 
            Height          =   285
            Left            =   12180
            MaxLength       =   4
            TabIndex        =   194
            Top             =   220
            Width           =   1335
         End
         Begin VB.TextBox txtNombreVia 
            Height          =   285
            Left            =   5640
            MaxLength       =   50
            TabIndex        =   193
            Top             =   220
            Width           =   3255
         End
         Begin VB.TextBox txtCodVia 
            Height          =   285
            Left            =   1260
            TabIndex        =   192
            Top             =   220
            Width           =   375
         End
         Begin VB.TextBox txtDesVia 
            Height          =   285
            Left            =   1650
            TabIndex        =   191
            Top             =   220
            Width           =   2055
         End
         Begin VB.Label Label46 
            AutoSize        =   -1  'True
            Caption         =   "Numero de Via"
            Height          =   195
            Left            =   9030
            TabIndex        =   209
            Top             =   265
            Width           =   1050
         End
         Begin VB.Label Label45 
            AutoSize        =   -1  'True
            Caption         =   "Distrito"
            Height          =   195
            Left            =   120
            TabIndex        =   208
            Top             =   900
            Width           =   480
         End
         Begin VB.Label Re 
            AutoSize        =   -1  'True
            Caption         =   "Referencia"
            Height          =   195
            Left            =   9030
            TabIndex        =   207
            Top             =   570
            Width           =   780
         End
         Begin VB.Label Label44 
            AutoSize        =   -1  'True
            Caption         =   "Nombre de Zona"
            Height          =   195
            Left            =   4320
            TabIndex        =   206
            Top             =   570
            Width           =   1200
         End
         Begin VB.Label Label43 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Zona"
            Height          =   195
            Left            =   120
            TabIndex        =   205
            Top             =   600
            Width           =   960
         End
         Begin VB.Label Label42 
            AutoSize        =   -1  'True
            Caption         =   "Interior"
            Height          =   195
            Left            =   11610
            TabIndex        =   204
            Top             =   265
            Width           =   480
         End
         Begin VB.Label Label41 
            AutoSize        =   -1  'True
            Caption         =   "Nombre de Via"
            Height          =   195
            Left            =   4320
            TabIndex        =   203
            Top             =   265
            Width           =   1050
         End
         Begin VB.Label Label40 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Via"
            Height          =   195
            Left            =   120
            TabIndex        =   202
            Top             =   265
            Width           =   810
         End
      End
      Begin VB.Frame Fra_Cuspp 
         Height          =   500
         Left            =   5610
         TabIndex        =   155
         Top             =   3705
         Width           =   8145
         Begin VB.TextBox Txt_Cuspp 
            Height          =   285
            Left            =   675
            TabIndex        =   37
            Top             =   150
            Width           =   1605
         End
         Begin VB.TextBox Txt_Codigo 
            Height          =   285
            Left            =   2730
            MaxLength       =   3
            TabIndex        =   38
            Top             =   150
            Width           =   495
         End
         Begin VB.TextBox txtDescripcion 
            Height          =   285
            Left            =   3240
            TabIndex        =   39
            Top             =   150
            Width           =   3195
         End
         Begin MSComCtl2.DTPicker DTPFechaAfp 
            Height          =   315
            Left            =   6480
            TabIndex        =   40
            Top             =   150
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   133365761
            CurrentDate     =   39041
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Cuspp"
            Height          =   195
            Left            =   120
            TabIndex        =   157
            Top             =   195
            Width           =   450
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "AFP"
            Height          =   195
            Left            =   2400
            TabIndex        =   156
            Top             =   195
            Width           =   300
         End
      End
      Begin VB.Frame Fra_Sistema 
         Caption         =   "&A"
         Height          =   500
         Left            =   150
         TabIndex        =   34
         Top             =   3705
         Width           =   5430
         Begin VB.OptionButton optAfiliar 
            Caption         =   "POR AFILIAR"
            Height          =   195
            Left            =   1830
            TabIndex        =   242
            Top             =   240
            Value           =   -1  'True
            Width           =   1305
         End
         Begin VB.OptionButton optJub 
            Caption         =   "JUB"
            Height          =   195
            Left            =   4740
            TabIndex        =   223
            Top             =   240
            Width           =   645
         End
         Begin VB.OptionButton Opt_Snp 
            Caption         =   "SNP"
            Height          =   195
            Left            =   3990
            TabIndex        =   36
            Top             =   240
            Width           =   645
         End
         Begin VB.OptionButton Opt_Afp 
            Caption         =   "AFP"
            Height          =   195
            Left            =   3240
            TabIndex        =   35
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label39 
            AutoSize        =   -1  'True
            Caption         =   "Sistema De &Pensiones"
            Height          =   195
            Left            =   120
            TabIndex        =   158
            Top             =   225
            Width           =   1590
         End
      End
      Begin VB.Frame Frame12 
         Height          =   945
         Left            =   150
         TabIndex        =   119
         Top             =   4155
         Width           =   13605
         Begin VB.ComboBox Cbo_Moneda 
            Height          =   315
            Left            =   10290
            TabIndex        =   49
            Top             =   495
            Width           =   3225
         End
         Begin VB.TextBox Txt_Cuenta_cts 
            Height          =   285
            Left            =   5850
            TabIndex        =   48
            Top             =   495
            Width           =   2745
         End
         Begin VB.TextBox Txt_Banco_cts 
            Height          =   285
            Left            =   2040
            TabIndex        =   47
            Top             =   495
            Width           =   2715
         End
         Begin VB.TextBox Txt_CodBanco_cts 
            Height          =   285
            Left            =   1650
            TabIndex        =   46
            Top             =   495
            Width           =   375
         End
         Begin VB.TextBox Txt_CodBanco 
            Height          =   285
            Left            =   1650
            TabIndex        =   41
            Top             =   200
            Width           =   375
         End
         Begin VB.TextBox Txt_Banco 
            Height          =   285
            Left            =   2040
            TabIndex        =   42
            Top             =   200
            Width           =   2715
         End
         Begin VB.TextBox Txt_Cuenta 
            Height          =   285
            Left            =   5850
            TabIndex        =   43
            Top             =   195
            Width           =   2745
         End
         Begin VB.TextBox txtDesTipoCuenta 
            Height          =   285
            Left            =   10680
            TabIndex        =   45
            Top             =   200
            Width           =   2805
         End
         Begin VB.TextBox txtCodTipoCuenta 
            Height          =   285
            Left            =   10290
            TabIndex        =   44
            Top             =   200
            Width           =   375
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Moneda"
            Height          =   195
            Left            =   8760
            TabIndex        =   125
            Top             =   555
            Width           =   585
         End
         Begin VB.Label Label33 
            AutoSize        =   -1  'True
            Caption         =   "Cuenta CTS"
            Height          =   195
            Left            =   4830
            TabIndex        =   124
            Top             =   540
            Width           =   870
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            Caption         =   "Banco Deposito CTS"
            Height          =   195
            Left            =   120
            TabIndex        =   123
            Top             =   540
            Width           =   1500
         End
         Begin VB.Label Label36 
            AutoSize        =   -1  'True
            Caption         =   "Banco Deposito"
            Height          =   195
            Left            =   120
            TabIndex        =   122
            Top             =   245
            Width           =   1140
         End
         Begin VB.Label Label37 
            AutoSize        =   -1  'True
            Caption         =   "Cuenta"
            Height          =   195
            Left            =   4830
            TabIndex        =   121
            Top             =   240
            Width           =   510
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Cuenta Depo"
            Height          =   195
            Left            =   8760
            TabIndex        =   120
            Top             =   240
            Width           =   1530
         End
      End
      Begin VB.Frame Frame1 
         Height          =   525
         Left            =   150
         TabIndex        =   153
         Top             =   5085
         Width           =   4590
         Begin VB.ComboBox Cbo_Categoria 
            Height          =   315
            Left            =   990
            TabIndex        =   50
            Top             =   165
            Width           =   3135
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   270
            Left            =   4140
            TabIndex        =   51
            Top             =   165
            Width           =   300
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Categoria"
            Height          =   195
            Left            =   120
            TabIndex        =   154
            Top             =   225
            Width           =   675
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "&B"
         Height          =   525
         Left            =   4740
         TabIndex        =   52
         Top             =   5085
         Width           =   2610
         Begin VB.OptionButton Option2 
            Caption         =   "No"
            Height          =   195
            Left            =   1950
            TabIndex        =   54
            Top             =   225
            Width           =   525
         End
         Begin VB.OptionButton Option1 
            Caption         =   "Si"
            Height          =   195
            Left            =   1470
            TabIndex        =   53
            Top             =   225
            Width           =   450
         End
         Begin VB.Label Label47 
            Caption         =   "FUNCIONARIO"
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
            Left            =   120
            TabIndex        =   111
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame3 
         Height          =   560
         Left            =   4740
         TabIndex        =   151
         Top             =   5550
         Width           =   2610
         Begin VB.TextBox Txt_Adelanto_Quincena 
            Height          =   285
            Left            =   1470
            TabIndex        =   59
            Top             =   200
            Width           =   1005
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Quincena"
            Height          =   195
            Left            =   120
            TabIndex        =   152
            Top             =   245
            Width           =   690
         End
      End
      Begin VB.Frame Frame4 
         Height          =   560
         Left            =   150
         TabIndex        =   149
         Top             =   5550
         Width           =   4590
         Begin VB.ComboBox Cbo_Condicion 
            Height          =   315
            Left            =   990
            TabIndex        =   58
            Top             =   150
            Width           =   3135
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Condicion"
            Height          =   195
            Left            =   120
            TabIndex        =   150
            Top             =   210
            Width           =   705
         End
      End
      Begin VB.Frame Frame5 
         Height          =   560
         Left            =   8220
         TabIndex        =   147
         Top             =   5550
         Width           =   5535
         Begin VB.TextBox txtCodClaseTrabajador 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1590
            TabIndex        =   60
            Top             =   180
            Width           =   375
         End
         Begin VB.TextBox txtDesClaseTrabajador 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1980
            TabIndex        =   61
            Top             =   180
            Width           =   3435
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Clase Trabajador"
            Height          =   195
            Left            =   120
            TabIndex        =   148
            Top             =   225
            Width           =   1200
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "&T"
         Height          =   525
         Left            =   150
         TabIndex        =   89
         Top             =   8595
         Width           =   7965
         Begin VB.TextBox txtDesTipoTrabajador 
            Height          =   285
            Left            =   2190
            TabIndex        =   91
            Top             =   180
            Width           =   5685
         End
         Begin VB.TextBox txtCodTipoTrabajador 
            Height          =   285
            Left            =   1800
            TabIndex        =   90
            Top             =   180
            Width           =   375
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Trabajador"
            Height          =   195
            Left            =   150
            TabIndex        =   140
            Top             =   225
            Width           =   1125
         End
      End
      Begin MSComCtl2.DTPicker dtpFechaEmisionDNI 
         Height          =   315
         Left            =   1800
         TabIndex        =   245
         Top             =   1140
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   133365761
         CurrentDate     =   39041
      End
      Begin VB.Label Label68 
         Caption         =   "Fecha Emisión Doc."
         Height          =   255
         Left            =   150
         TabIndex        =   244
         Top             =   1170
         Width           =   1575
      End
      Begin VB.Label Label63 
         AutoSize        =   -1  'True
         Caption         =   "Cod Trabajador"
         Height          =   195
         Left            =   8520
         TabIndex        =   182
         Top             =   225
         Width           =   1095
      End
      Begin VB.Label Label57 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Nac."
         Height          =   195
         Left            =   6150
         TabIndex        =   170
         Top             =   840
         Width           =   705
      End
      Begin VB.Label Label56 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Ing."
         Height          =   195
         Left            =   8520
         TabIndex        =   169
         Top             =   840
         Width           =   630
      End
      Begin VB.Label Label55 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Cese."
         Height          =   195
         Left            =   11250
         TabIndex        =   168
         Top             =   840
         Width           =   765
      End
      Begin VB.Label Label53 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Paterno"
         Height          =   195
         Left            =   150
         TabIndex        =   167
         Top             =   525
         Width           =   1155
      End
      Begin VB.Label Label52 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Materno"
         Height          =   195
         Left            =   4200
         TabIndex        =   166
         Top             =   525
         Width           =   1185
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nombres"
         Height          =   195
         Left            =   8520
         TabIndex        =   165
         Top             =   525
         Width           =   630
      End
      Begin VB.Label Label54 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   150
         TabIndex        =   164
         Top             =   225
         Width           =   525
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   4200
         TabIndex        =   163
         Top             =   225
         Width           =   1125
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nº"
         Height          =   195
         Left            =   4200
         TabIndex        =   162
         Top             =   1740
         Width           =   180
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Documento"
         Height          =   195
         Left            =   150
         TabIndex        =   161
         Top             =   855
         Width           =   1185
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Autogenerado"
         Height          =   195
         Left            =   180
         TabIndex        =   160
         Top             =   2190
         Width           =   1005
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Sexo"
         Height          =   195
         Left            =   11250
         TabIndex        =   159
         Top             =   225
         Width           =   360
      End
   End
End
Attribute VB_Name = "frmNuevoTrabajador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public REQUERIMIENTO As Integer
Public SECUENCIA As Integer

Public codigo As String
Public Descripcion As String
Public scod_fabrica As String
'Dim rstAux As ADODB.Recordset
Dim strSQL As String
Public SAfp As String
Public SSnp As String
Public sjub  As String
Public SAfiliar  As String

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

Public sNivelEstudio As String
Public sInstiEdu As String
Public sCarrera As String
Public sAnnoEgreso As String
Public sIndicadorIE As String

Private Sub Cbo_Categoria_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
       txtCodTipoRemuneracion.SetFocus
    End If
End Sub

Private Sub Cbo_Condicion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Txt_Adelanto_Quincena.SetFocus
    End If
End Sub

Private Sub Cbo_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Cbo_Categoria.SetFocus
    End If
End Sub

Private Sub cmdBuscarCargo_Click()

     If Trim(txtCodArea.Text) = "" Then
      
             MsgBox "Primero debe ingresar el Area Cap", vbCritical, "Atención"
        Exit Sub
          
      End If

    Load Frm_Cargos_Trabajadores
    Frm_Cargos_Trabajadores.txtFabrica.Text = Txtcod_Fabrica
    Frm_Cargos_Trabajadores.txtFabrica_Descripcion.Text = TxtNom_Fabrica
    Frm_Cargos_Trabajadores.Show vbModal
End Sub

Private Sub CmdCerrar_Click()
    fraReingreso.Visible = False
End Sub

Private Sub cmdFichaPersonal_Click()

    With FrmEstudiosRealizados
        Set .oParent = Me
            .Show vbModal
        
        sNivelEstudio = .sNivelEstudio
        sInstiEdu = .sInstiEdu
        sCarrera = .sCarrera
        sAnnoEgreso = .sAnnoEgreso
        sIndicadorIE = .sIndicadorIE
        
    End With
    Unload FrmEstudiosRealizados
    Set FrmEstudiosRealizados = Nothing
    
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
        Set .oParent = Me
        .Cod_Fabrica = Txtcod_Fabrica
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
       Me.txtCodNivelEducativo.SetFocus
    End If
End Sub

Private Sub dtpFechaEmisionDNI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Me.Txt_centro.SetFocus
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

    FillMoneda
    FillCategoria
    FillCondicion
    DTPFechaAfp.Value = ""
    frmTipoPension.Visible = False
    frmSituacionEps.Visible = False
    frmSctrSalud.Visible = True
    frmSctrPension.Visible = True
    frmRegimenPensionario.Visible = False
    Me.dtpFec_Termino_Contrato.Value = ""
    dtpFechaIngreso = Date
    
    dtpFechaCese = Date
    dtpFechaNacimiento = Date
    dtpFechaEmisionDNI = Date
    
    dtpFechaCese = ""
    dtpFechaNacimiento = ""
    dtpFechaEmisionDNI = ""
    
    dtpFechaIngresoLinea = ""
    dtpFechaLiquidacion = ""

    '-----------------
'    txtCodNacionalidad = "026"
'    txtDesNacionalidad = "PERU"
    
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
    
    txtCodSctrSalud.Text = "2"
    txtCodSctrPension.Text = "2"
    
    txtDesSctrSalud.Text = "EPS"
    txtDesSctrPension.Text = "SEGURO PRIVADO"
    
    txtCodTipoRemuneracion = "1"
    txtDesTipoRemuneracion = "fija"
    txtCodTipoCuenta = "1"
    txtDesTipoCuenta = "Ahorros"
    txtCodClaseTrabajador = "01"
    txtDesClaseTrabajador = "Trabajador"
    
    'Cbo_Moneda.ListIndex = 6
    BuscaCombo "SOL", 1, Cbo_Moneda
    SAfiliar = "S"
    SAfp = "N"
    SSnp = "N"
    sjub = "N"
        
    Me.Txt_Adelanto_Quincena = "0"
    Me.txtMontoCreVtaSaldo = "0"
    Me.txtCodSituacionEps = "11"
    Me.txtDesSituacionEps = "ACTIVO O SUBSIDIADO/NO AFILIADO A EPS"
    
    strSQL = "SELECT DBO.RH_Obtiene_Centro_costos_Default('001')"
    Txt_centro = DevuelveCampo(strSQL, cCONNECT)
    
    strSQL = "select Descripcion from Rh_Centros_Costos where Cod_CenCost = '" & Txt_centro & "'  AND cod_fabrica = '001'"
    Txt_Descosto = DevuelveCampo(strSQL, cCONNECT)
    
    Fra_Cuspp.Visible = False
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
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub optAfiliar_Click()
    Fra_Cuspp.Visible = False
    DTPFechaAfp.Visible = False
    
    SAfp = "N"
    SSnp = "N"
    sjub = "N"
    SAfiliar = "S"
    Txt_Cuspp = ""
    Txt_Codigo = ""
    txtDescripcion = ""
    DTPFechaAfp.Value = ""
End Sub

Private Sub optJub_Click()
    Fra_Cuspp.Visible = False
    DTPFechaAfp.Visible = False
    SAfp = "N"
    SSnp = "N"
    sjub = "S"
    SAfiliar = "N"
    Txt_Cuspp = ""
    Txt_Codigo = ""
    txtDescripcion = ""
    DTPFechaAfp.Value = ""
End Sub

Private Sub Opt_Afp_Click()
    Fra_Cuspp.Visible = True
    DTPFechaAfp.Visible = True
    SAfp = "S"
    SSnp = "N"
    sjub = "N"
    SAfiliar = "N"
    Txt_Cuspp.SetFocus
End Sub

Private Sub Opt_Afp_GotFocus()
    If Opt_Afp.Value Then
        Call Opt_Afp_Click
    End If
End Sub

Private Sub Opt_Snp_Click()
    Fra_Cuspp.Visible = False
    DTPFechaAfp.Visible = False
    
    SAfp = "N"
    SSnp = "S"
    sjub = "N"
    SAfiliar = "N"
    Txt_Cuspp = ""
    Txt_Codigo = ""
    txtDescripcion = ""
    DTPFechaAfp.Value = ""
    'Txt_CodBanco.SetFocus
End Sub

Private Sub optAfiliadoEps_Click()
    frmSituacionEps.Visible = True
    lblSituacion.Caption = "Situacion EPS"
    txtCodSituacionEps = ""
    txtDesSituacionEps = ""
    frmEps.Visible = True
    AfiEps = "S"
    
    If Me.Visible Then
        txtCodSituacionEps.SetFocus
    End If
End Sub

Private Sub optEsSaludVida_Click()
    EsSaVi = "S"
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

Private Sub optNoAfiliadoEps_Click()
    frmSituacionEps.Visible = True
    lblSituacion.Caption = "Situacion NO EPS"
    txtCodSituacionEps = ""
    txtDesSituacionEps = ""
    txtCodEps = ""
    txtDesEps = ""
    frmEps.Visible = False
    AfiEps = "N"
    'txtCodSituacionEps.SetFocus
End Sub

Private Sub optNoDiscapasitado_Click()
    Discapa = "N"
End Sub

Private Sub optNoEsSaludVida_Click()
    EsSaVi = "N"
End Sub

Private Sub optNoSCTRPension_Click()
    frmSctrPension.Visible = False
    SctrPension = "N"
    txtCodSctrPension = ""
    txtDesSctrPension = ""
End Sub

Private Sub optNoSctrSalud_Click()
    frmSctrSalud.Visible = False
    SctrSalud = "N"
    'lblEsSalud.Caption = "No ESSALUD Vida"
    txtCodSctrSalud = ""
    txtDesSctrSalud = ""
    optAfiliadoEps.Value = False
    optNoAfiliadoEps = True
End Sub

Private Sub optNoSindicalizado_Click()
    Sindica = "N"
End Sub

Private Sub optNoTrabajadorPensionista_Click()
    frmTipoPension.Visible = False
    frmRegimenPensionario.Visible = False
    TrabaPensio = "N"
    txtCodTipoPension = ""
    txtDesTipoPension = ""
    txtCodRegPensi = ""
    txtDesRegPensi = ""
End Sub

Private Sub optSiDiscapasitado_Click()
    Discapa = "S"
End Sub

Private Sub optSiSCTRPension_Click()
    frmSctrPension.Visible = True
    SctrPension = "S"
    
    If Me.Visible Then
       txtCodSctrPension.SetFocus
    End If
End Sub

Private Sub optSiSctrSalud_Click()
    frmSctrSalud.Visible = True
    SctrSalud = "S"
    
    If Me.Visible Then
        txtCodSctrSalud.SetFocus
    End If
End Sub

Private Sub optSiSindicalizado_Click()
    Sindica = "S"
End Sub

Private Sub optTrabajadorPensionista_Click()
    frmTipoPension.Visible = True
    frmRegimenPensionario.Visible = True
    TrabaPensio = "S"
    
    If Me.Visible Then
        txtCodTipoPension.SetFocus
    End If
End Sub

Private Sub Txt_Adelanto_Quincena_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Adelanto_Quincena.Text) <> "" Then txtCodSituacionEps.SetFocus 'Me.FunctButt1.SetFocus
        Me.txtCodSituacionEps.SetFocus
    Else
        Call SoloNumeros(Me.Txt_Adelanto_Quincena, KeyAscii, True, 2)
    End If
    'txtCodClaseTrabajador.SetFocus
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

Private Sub Txt_Autogenerado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'Opt_Afp.SetFocus
        Me.txtCodNivelEducativo.SetFocus
    End If
End Sub

Private Sub Txt_Banco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Busca_banco 2
        Txt_Cuenta.SetFocus
    End If
End Sub

Private Sub Txt_Cargo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodArea.Text) <> "" Then
            BuscaCargo (2)
        Else
            MsgBox "Primero debe ingresar el Area Cap", vbCritical, "Atención"
        End If
    End If
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        Call BuscaCosto(1)
'   End If
End Sub

Private Sub Txt_CodBanco_cts_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Busca_banco_cts (1)
        If Txt_CodBanco_cts = "" Then Busca_banco_cts (2)
        Txt_Cuenta_cts.SetFocus
    End If
End Sub

Private Sub Txt_CodBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Busca_banco (1)
        If Txt_CodBanco = "" Then Busca_banco (2)
        Txt_Cuenta.SetFocus
    End If
End Sub

Private Sub Txt_Codcargo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodArea.Text) <> "" Then
            Call BuscaCargo(1)
        Else
            MsgBox "Primero debe ingresar el Area Cap", vbCritical, "Atención"
        End If
    End If
End Sub

Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Txt_Codigo <> "" Then
            BUSCA_AFP (1)
        Else
            BUSCA_AFP (2)
        End If
        'Txt_CodBanco.SetFocus
        DTPFechaAfp.SetFocus
    End If
End Sub

Private Sub Txt_Cuenta_cts_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Cbo_Moneda.SetFocus
    End If
End Sub

Private Sub Txt_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCodTipoCuenta.SetFocus
    End If
End Sub

Private Sub Txt_Cuspp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Txt_Codigo.SetFocus
    Else
        If IsNumeric(Chr(KeyAscii)) Or (UCase$(Chr(KeyAscii)) <> LCase$(Chr(KeyAscii))) Or KeyAscii = 8 Then
        Else
          KeyAscii = 0
        End If
    End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        BuscaCosto 2
'    End If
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
        'Call ReingresoPersonal
        'Txt_centro.SetFocus
        
        '******************************
         Txt_Autogenerado.SetFocus
'           Txt_Codcargo.SetFocus
        '*****************************
        
        FrmMsgNoDeseado.Visible = ValidaPersonalNoDeseado
        
    End If
End Sub

Sub ReingresoPersonal()
Dim strSQL As String
Dim adoRs As Recordset

    If Txt_Numero.Text = "" Then Exit Sub
    
    strSQL = " EXEC RH_Valida_Reingreso_Personal '" & Txtcod_Fabrica.Text & "' ,'" & Txt_Numero.Text & "','1'"
    Set adoRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    lstMensajes.Clear
    lblMensaje.Caption = ""
    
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
            fraReingreso.Visible = True
            adoRs.MoveNext
        Loop
    End If

Exit Sub
errx:
  lblMensaje.Caption = "Reingreso NO ACEPTADO"
  lblMensaje.ForeColor = &HFF&
  ErrorHandler err, "REINGRESO DE PERSONAL"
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
            Txt_TipoPs.SetFocus
        End If
    End If
End Sub

Private Sub TxtCod_Planta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaPlanta (1)
    End If
End Sub

Private Sub txtCodArea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Busca_Area (1)
        Busca_Centro_Costo
    End If
End Sub

Private Sub txtCodClaseTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaClaseTrabajador (1)
    End If
End Sub

Private Sub txtCodDistritoDomicilio_KeyPress(KeyAscii As Integer)
Dim fubi As New frm_Mantenimiento_Ubigeo
    If KeyAscii = 13 Then
        If txtCodDistritoDomicilio = "" Then
          frm_Mantenimiento_Ubigeo.Show 1
          txtCodDistritoDomicilio.Text = frm_Mantenimiento_Ubigeo.CodDistrito
          txtDesDistritoDomicilio.Text = frm_Mantenimiento_Ubigeo.DesDistrito
        Else
                strSQL = "select descripcion from tg_ubigeo  where cod_ubigeo='" & txtCodDistritoDomicilio & "' and substring(cod_ubigeo,5,6)<>'00'"
                txtDesDistritoDomicilio.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        End If
        Txt_CodBanco.SetFocus
    End If
End Sub

Private Sub txtCodDistritoMuni_KeyPress(KeyAscii As Integer)
Dim fubi As New frm_Mantenimiento_Ubigeo
    If KeyAscii = 13 Then
        If txtCodDistritoMuni = "" Then
            frm_Mantenimiento_Ubigeo.Show 1
            txtCodDistritoMuni.Text = frm_Mantenimiento_Ubigeo.CodDistrito
            txtDesDistritoMuni.Text = frm_Mantenimiento_Ubigeo.DesDistrito
        Else
            strSQL = "select descripcion from tg_ubigeo  where cod_ubigeo='" & txtCodDistritoMuni & "' and substring(cod_ubigeo,5,6)<>'00'"
            txtDesDistritoMuni.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        End If
        'If txtCodSctrSalud = "2" Then
        '   txtCodEps.SetFocus
        'Else
        '   txtCodTipoTrabajador.SetFocus
        'End If
        Me.txtMontoCreVtaSaldo.SetFocus
    End If
End Sub

Private Sub txtCodEps_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaEPS (1)
    End If
End Sub

Private Sub txtCodEstadoCivil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaEstadoCivil (1)
    End If
End Sub

Private Sub txtCodModalidadContrato_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaModalidadContrato (1)
                            
        'If Me.Txtcod_Fabrica.Text = "" Or Me.Txt_TipoPs.Text = "" Or Me.txtCodTrabajador.Text = "" Or IsNull(Me.dtpFechaIngreso.Value) = True Then
        '    MsgBox "Debe ingresar la fabrica, el tipo de trabajador, el código del trabajador y la fecha de ingreso"
        '    Exit Sub
        'Else
        '    strSQL = "SELECT  DBO.RH_Obtiene_Fec_Fin_Contrato_Inicial ('" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_TipoPs.Text) & "','" & Trim(txtCodTrabajador.Text) & "','" & Trim(dtpFechaIngreso.Value) & "')"
        '    dtpFec_Termino_Contrato.Value = DevuelveCampo(strSQL, cCONNECT)
        '    dtpFec_Termino_Contrato.Value = ""
        'End If
    End If
End Sub

Private Sub txtcodnacionalidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaNacionalidad (1)
    End If
End Sub

Private Sub txtCodNivelEducativo_keyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaNivelEducativo (1)
    End If
End Sub

Private Sub Busca_Centro_Costo()
Dim sCentro_Costo As String

If Trim(txtCodArea.Text) <> "" Then
    sCentro_Costo = Trim(DevuelveCampo("SELECT DBO.RH_DEVUELVE_CAP_CENTRO_COSTO ('" & Trim(txtCodArea.Text) & "')", cCONNECT))
    
    Txt_centro.Text = ""
    Txt_Descosto.Text = ""
    
    If sCentro_Costo <> "" Then
        Txt_centro.Text = Mid(sCentro_Costo, 1, InStr(sCentro_Costo, "-") - 1)
        Txt_Descosto.Text = Mid(sCentro_Costo, InStr(sCentro_Costo, "-") + 1, Len(sCentro_Costo))
    Else
        MsgBox "El CAP Area elegida no tiene un Centro de Costo Asignado", vbCritical, "Error"
        txtCodArea.Text = ""
        txtDesArea.Text = ""
    End If
End If

End Sub
Private Sub txtCodPuesto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Busca_Puesto (1)
        'Busca_Centro_Costo
    End If
End Sub

Private Sub txtCodRegPensi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaRegimenPensionario (1)
    End If
End Sub

Private Sub txtCodSctrSalud_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaSCTRSalud (1)
    End If
End Sub

Private Sub txtCodSituacionEps_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaSituacionEPS (1)
    End If
End Sub

Private Sub txtCodSctrPension_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaSctrPension (1)
    End If
End Sub

Private Sub txtCodTipoPension_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoPension (1)
    End If
End Sub

Private Sub txtCodTipoRemuneracion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoRemuneracion (1)
    End If
End Sub

Private Sub txtCodTipoTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoTrabajador (1)
    End If
End Sub

Private Sub txtCodTipoCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoCuenta (1)
    End If
End Sub

Private Sub txtCodTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtCodTrabajador.Text <> "" Then
            txt_ApTrabajador.SetFocus
        End If
    End If
End Sub

Private Sub txtCodVia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaVia (1)
    End If
End Sub

Private Sub txtCodTipoZona_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoZona (1)
    End If
End Sub

Private Sub TxtDes_Planta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaPlanta (2)
    End If
End Sub

Private Sub txtDesArea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Busca_Area (2)
        Busca_Centro_Costo
    End If
End Sub

Private Sub txtDesClaseTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaClaseTrabajador (2)
    End If
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BUSCA_AFP (2)
    End If
End Sub

Public Sub BUSCA_AFP(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Afp_Personal WHERE Cod_Afp = '" & Trim(Me.Txt_Codigo.Text) & "'"
                    Me.txtDescripcion = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Afp as 'Código', Descripción as 'Descripción' FROM Rh_Afp_Personal WHERE Descripción LIKE '%" & Trim(Me.txtDescripcion.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Cod_Afp as 'Código', Descripción AS 'Descripción' FROM Rh_Afp_Personal ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Codigo = Trim(codigo)
                        Me.txtDescripcion = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA AFP"
End Sub

Public Sub BuscaCosto(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_CenCost as Codigo, Descripcion as Descripcion from Rh_Centros_Costos where Cod_CenCost like '%" & Trim(Txt_centro.Text) & "%' order by Cod_CenCost"
        
    Else
        oTipo.sQuery = "select Cod_CenCost as Codigo, Descripcion as Descripcion from Rh_Centros_Costos where Descripcion like '%" & Trim(Txt_Descosto.Text) & "%' order by Cod_CenCost"
    
    End If
    
    oTipo.Caption = "Buscar Costo"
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
        Txt_centro.Text = codigo
        Txt_Descosto.Text = Descripcion
        
        codigo = "": Descripcion = ""
        'vCod_costo = DevuelveCampo("select Cod_CenCost from Rh_Centros_Costos where Cod_CenCost ='" & Trim(Txt_centro.Text) & "' order by Cod_CenCost", cCONNECT)
        Txt_Codcargo.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub


Public Sub BUSCA_TIPO(Tipo As Integer)
'Public Sub BUSCA_TIPO(Opcion As String)
'On Error GoTo Fin
'Dim iCol As Long
'
'    Txt_centro = Trim(Txt_centro)
'    Txt_Descosto = Trim(Txt_Descosto)
'
'    strSQL = "Rh_Muestra_TipoDocumento '" & Opcion & "','" & Txt_Tipo & "','" & Txt_Documento & "'"
'
'    Txt_Tipo = ""
'    Txt_Documento.Tag = ""
'    Txt_Documento = ""
'
'    With frmBusqGeneral
'        Set .oParent = Me
'        .sQuery = strSQL
'        .Cargar_Datos
'        Codigo = ".."
'        Set rstAux = .DGridLista.ADORecordset
'        .DGridLista.Columns("Cod_TipoDocIde").Caption = "Codigo"
'        .DGridLista.Columns("Cod_TipoDocIde").Width = 700
'        .DGridLista.Columns("descripcion").Caption = "Tipo Documento"
'        .DGridLista.Columns("descripcion").Width = 5000
'
'        If rstAux.RecordCount > 1 Then .Show vbModal
'
'        If Codigo <> "" And rstAux.RecordCount > 0 Then
'            Txt_Tipo = Trim(rstAux!Cod_TipoDocIde)
'            Txt_Tipo.Tag = Trim(rstAux!Cod_TipoDocIde)
'            Txt_Documento = Trim(rstAux!Descripcion)
'        End If
'
'    End With
'    Unload frmBusqGeneral
'    Set frmBusqGeneral = Nothing
'    rstAux.Close
'    Set rstAux = Nothing
'
'Exit Sub
'Fin:
'On Error Resume Next
'    Unload frmBusqGeneral
'
'    Set frmBusqGeneral = Nothing
'    rstAux.Close
'    Set rstAux = Nothing
'    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
'    "Búsqueda de Tipo Documento (" & Opcion & ")"
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset
    If Tipo = 1 Then
        Set oTipo.oParent = Me
        
        oTipo.sQuery = "select Cod_TipoDocIde as Codigo, descripcion as Descripcion from Rh_Tipo_Documentos_Identificacion"
        
        oTipo.Caption = "Buscar Tipo de Documento"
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
            Txt_Tipo.Text = codigo
            Txt_Documento.Text = Descripcion
            
            codigo = "": Descripcion = ""
            
            Txt_Autogenerado.SetFocus
        End If
        Unload oTipo
        Set oTipo = Nothing
        Set Rs = Nothing
        
    ElseIf Tipo = 2 Then
            strSQL = "Select descripcion from Rh_Tipo_Documentos_Identificacion where Cod_TipoDocIde='" & Txt_Tipo & "'"
            Txt_Documento.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    End If
End Sub

Public Sub Busca_banco(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_centro = Trim(Txt_centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_Banco '" & Opcion & "','" & Txt_CodBanco & "','" & Txt_Banco & "'"
    
    Txt_CodBanco = ""
    Txt_CodBanco.Tag = ""
    Txt_Banco = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Banco").Caption = "Codigo"
        .DGridLista.Columns("Cod_Banco").Width = 700
        .DGridLista.Columns("Nom_Banco").Caption = "Banco"
        .DGridLista.Columns("Nom_Banco").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodBanco = Trim(rstAux!Cod_Banco)
            Txt_CodBanco.Tag = Trim(rstAux!Cod_Banco)
            Txt_Banco = Trim(rstAux!nom_banco)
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
    "Búsqueda de Banco (" & Opcion & ")"
End Sub

Sub Grabar()
Dim sRows As Integer
On Error GoTo hand
Dim sSexo As String
    
    FrmMsgNoDeseado.Visible = ValidaPersonalNoDeseado
    
    If FrmMsgNoDeseado.Visible = True Then Exit Sub
    
    If DTPFechaAfp.Value = "" Then
        DTPFechaAfp.Value = ""
    End If
    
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

    'validamos la caja de texto dni para impedir los puntos y las comas
    For i = 1 To Len(Txt_Cuenta.Text)
       
         If Mid(Txt_Cuenta.Text, i, 1) = "." Or Mid(Txt_Cuenta.Text, i, 1) = "," Then
            MsgBox "El número de cuenta corriente no debe contener puntos ni comas...PORFAVOR VERIFIQUE!", vbExclamation
            Exit Sub
         End If
           
    Next i
    
    If Len(Trim(Txt_Cuspp.Text)) > 0 Then
        If Len(Trim(Txt_Cuspp.Text)) <= 6 Then
            MsgBox "El Cuspp debe contener más de 6 dígitos...PORFAVOR VERIFIQUE!", vbExclamation
            Exit Sub
        End If
        
        If ValidaCuspp = True Then
            MsgBox "El Cuspp debe contener números y letras...PORFAVOR VERIFIQUE!", vbExclamation
            Exit Sub
        End If
    End If
    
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

    strSQL = "EXEC Rh_Ingresa_Operario '" & Me.Txtcod_Fabrica & "','" & Me.Txt_TipoPs & "','" & txtCodTrabajador.Text & _
    "','" & Txt_centro & "','" & Me.txt_ApTrabajador & " ','" & Me.txt_AmTrabajador & _
    "','" & Me.txt_NoTrabajador & "','" & Txt_Codigo & "','" & SSnp & _
    "','" & SAfp & "','" & Txt_Cuspp & "','" & Txt_CodBanco & "','" & Txt_Cuenta & _
    "'," & IIf(IsNull(Me.dtpFechaNacimiento.Value), "NULL", "'" & Me.dtpFechaNacimiento.Value & "'") & _
    ",'" & Txt_Tipo & "','" & Txt_Numero & "','" & Txt_CodBanco_cts & "','" & Txt_Cuenta_cts & _
    "','" & Left(Cbo_Moneda, 3) & "','" & Txt_Autogenerado & "','" & Left(Cbo_Categoria, 3) & _
    "','" & Txt_Adelanto_Quincena & "','" & Txt_Codcargo & "','" & Left(Cbo_Condicion, 2) & _
    "','" & IIf(Chk_Familia, "S", "N") & "','" & vusu & _
    "'," & IIf(IsNull(DTPFechaAfp.Value), "NULL", "'" & DTPFechaAfp.Value & "'") & ",'" & sSexo & _
    "','" & funcionario & "','" & txtCodNacionalidad.Text & "','" & txtCodNivelEducativo.Text & _
    "','" & txtCodModalidadContrato.Text & "','" & txtCodVia.Text & "','" & txtNombreVia.Text & _
    "','" & txtNumeroVia.Text & "','" & txtInterior.Text & "','" & txtCodTipoZona.Text & _
    "','" & txtNombreZona.Text & "','" & txtReferencia.Text & "','" & txtCodDistritoDomicilio.Text & _
    "','" & txtCodTipoCuenta.Text & "','" & txtCodTipoRemuneracion.Text & _
    "','" & txtCodClaseTrabajador.Text & "','" & SctrSalud & "','" & txtCodSctrSalud.Text & _
    "','" & EsSaVi & "','" & SctrPension & "','" & txtCodSctrPension.Text & "','" & Sindica & _
    "','" & TrabaPensio & "','" & txtCodTipoPension.Text & "','" & txtCodRegPensi.Text & _
    "','" & AfiEps & "','" & txtCodSituacionEps.Text & "','" & txtCodDistritoMuni.Text & _
    "','" & txtCodTipoTrabajador.Text & "','" & Discapa & "','" & txtCodEps.Text & _
    "','" & txtEmail.Text & "','" & txtMontoCreVtaSaldo.Text & "','" & Me.txtTeleFijo.Text & _
    "','" & Me.txtTeleCel.Text & "','" & Me.txtTeleEmerg.Text & "','" & Me.txtCodEstadoCivil.Text & _
    "'," & IIf(IsNull(Me.dtpFechaIngreso.Value), "NULL", "'" & Me.dtpFechaIngreso.Value & "'") & _
    "," & IIf(IsNull(Me.dtpFechaCese.Value), "NULL", "'" & Me.dtpFechaCese.Value & "'") & _
    "," & IIf(IsNull(Me.dtpFechaIngreso.Value), "NULL", "'" & Me.dtpFechaIngreso.Value & "'") & ",'" & vusu & "', '" & txtCodSector & "','" & txtCodLinea & "','" & txtCodEstablecimiento.Text & "'," & IIf(IsNull(dtpFec_Termino_Contrato.Value), "NULL", "'" & Me.dtpFec_Termino_Contrato.Value & "'") & ", " & CStr(iREQUERIMIENTO) & ", " & CStr(iSECUENCIA) & ",  '" & sjub & "','" & Trim(txtCodArea.Text) & "','','" & Trim(TxtCod_Planta.Text) & "','" & SAfiliar & "','" & sNivelEstudio & "','" & sInstiEdu & "','" & sCarrera & "','" & sAnnoEgreso & "','" & sIndicadorIE & "'," & IIf(IsNull(Me.dtpFechaEmisionDNI.Value), "NULL", "'" & Me.dtpFechaEmisionDNI.Value & "'") & ""

    Call ExecuteSQL(cCONNECT, strSQL)
    'MsgBox IIf(IsNull(DTPFechaAfp.Value), "NULL", "'" & DTPFechaAfp.Value & "'")

    If vemp = "03" Then
    
    Else
'        stipo = Txt_TipoPs
'        SCODTRAB = txtCodTrabajador
'        SCODFRABRICA = Txtcod_Fabrica
'        strSQL = "SELECT cod_fotocheck FROM TG_Operario where cod_fabrica= '" & SCODFRABRICA & "' and tip_trabajador='" & stipo & "' and cod_trabajador= '" & SCODTRAB & "'"
'        frmCodigoTrab.TXTBARRA.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    
'        frmCodigoTrab.Show 1
    End If

    Unload Me
    Exit Sub
hand:
    ErrorHandler err, "Sistema De Planillas"
End Sub

Private Function ValidaCuspp() As Boolean
    Dim X As Integer
    Dim iLen As Integer
    
    ValidaCuspp = True
    
    iLen = Len(Trim(Txt_Cuspp.Text))
    For X = 1 To iLen
        If IsNumeric(Mid(Trim(Txt_Cuspp.Text), X, 1)) = True Then
            ValidaCuspp = True
        Else
            ValidaCuspp = False
            Exit For
        End If
    Next X
End Function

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
Private Sub FillMoneda()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Cod_Moneda,Nom_Moneda as Descripcion from tg_moneda"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Moneda.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Moneda.AddItem !Cod_Moneda & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Moneda.ListCount > 0 Then Cbo_Moneda.ListIndex = 0
    Set rstAux = Nothing
End Sub

Public Sub Busca_banco_cts(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_centro = Trim(Txt_centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_Banco '" & Opcion & "','" & Txt_CodBanco_cts & "','" & Txt_Banco_cts & "'"
    
    Txt_CodBanco_cts = ""
    Txt_CodBanco_cts.Tag = ""
    Txt_Banco_cts = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Banco").Caption = "Codigo"
        .DGridLista.Columns("Cod_Banco").Width = 700
        .DGridLista.Columns("Nom_Banco").Caption = "Banco"
        .DGridLista.Columns("Nom_Banco").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodBanco_cts = Trim(rstAux!Cod_Banco)
            Txt_CodBanco_cts.Tag = Trim(rstAux!Cod_Banco)
            Txt_Banco_cts = Trim(rstAux!nom_banco)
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
    "Búsqueda de Banco (" & Opcion & ")"
End Sub

Public Sub FillCategoria()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Codigo_Categoria,Descripcion as Descripcion from Rh_Categoria_Personal"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Categoria.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Categoria.AddItem !Codigo_Categoria & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Categoria.ListCount > 0 Then Cbo_Categoria.ListIndex = 0
    Set rstAux = Nothing
End Sub

Public Sub BuscaCargo(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION " _
        & " where Flg_Estado='A' and cod_Ocupacion like '%" & Trim(Txt_Codcargo.Text) & "%' and " _
        & " cod_fabrica='" & Txtcod_Fabrica & "' and Cod_Ocupacion In (select RH_Cod_Puesto from RH_CAP_CUADRO_ASIGNACION where RH_Cod_Area='" & Trim(txtCodArea.Text) & "') " _
        & " order by Codigo"
        
        'oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION"
        Else
        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION " _
        & " where Flg_Estado='A' and Des_Ocupacion like '%" & Trim(Txt_Cargo.Text) & "%' and " _
        & " cod_fabrica='" & Txtcod_Fabrica & "' and Cod_Ocupacion In (select RH_Cod_Puesto from RH_CAP_CUADRO_ASIGNACION where RH_Cod_Area='" & Trim(txtCodArea.Text) & "') " _
        & " order by Descripcion"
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
        
        '**************************
        Me.FunctButt1.SetFocus
'        Txt_Autogenerado.SetFocus
        '**************************
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub FillCondicion()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select CodTipoTraba,Descripcion as Descripcion from Rh_Condicion_Trabajador"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Condicion.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Condicion.AddItem !CodTipoTraba & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Condicion.ListCount > 0 Then Cbo_Condicion.ListIndex = -1
    Set rstAux = Nothing
End Sub

Public Sub BuscaClaseTrabajador(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_clase_trabajador as Codigo, Des_clase_trabajador as Descripcion from rh_clase_trabajador where cod_clase_trabajador like '%" & txtCodClaseTrabajador & "%' order by codigo"
    Else
        oTipo.sQuery = "select cod_clase_trabajador as Codigo, Des_clase_trabajador as Descripcion from rh_clase_trabajador where Des_clase_trabajador like '%" & txtDesClaseTrabajador & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Clase Trabajador"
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
        txtCodClaseTrabajador.Text = codigo
        txtDesClaseTrabajador.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtCodSituacionEps.SetFocus
    Else
        txtCodClaseTrabajador.Text = ""
        txtDesClaseTrabajador.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaTipoPension(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_TipoPension as Codigo, Des_tipoPension as Descripcion from rh_tipoPension  where cod_TipoPension like '%" & txtCodTipoPension & "%' order by codigo"
    Else
        oTipo.sQuery = "select cod_TipoPension as Codigo, Des_tipoPension as Descripcion from rh_tipoPension where Des_tipoPension like '%" & txtDesTipoPension & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Tipo Pensión"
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
        txtCodTipoPension.Text = codigo
        txtDesTipoPension.Text = Descripcion
        codigo = "": Descripcion = ""
        txtCodRegPensi.SetFocus
    Else
        txtCodTipoPension.Text = ""
        txtDesTipoPension.Text = ""
    End If
    
    Unload oTipo
    
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaSituacionEPS(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    If Tipo = 1 Then
        If optAfiliadoEps = True Then
          oTipo.sQuery = "select cod_Situacion_eps as Codigo, Des_Situacion_eps as Descripcion from rh_situacion_eps where flg_seleccionable='S' and flg_afiliado='S' and cod_Situacion_eps like '%" & txtCodSituacionEps & "%' order by codigo"
          oTipo.Caption = "Buscar Tipo Pensión Afiliado a EPS"
        Else
          oTipo.sQuery = "select cod_Situacion_eps as Codigo, Des_Situacion_eps as Descripcion from rh_situacion_eps where flg_seleccionable='S' and flg_afiliado='N' and cod_Situacion_eps like '%" & txtCodSituacionEps & "%' order by codigo"
          oTipo.Caption = "Buscar Tipo Pensión No Afiliado a EPS"
        End If
    Else
        If optAfiliadoEps = True Then
          oTipo.sQuery = "select cod_Situacion_eps as Codigo, Des_Situacion_eps as Descripcion from rh_situacion_eps where flg_seleccionable='S' and flg_afiliado='S' and Des_Situacion_eps like '%" & txtDesSituacionEps & "%' order by descripcion"
          oTipo.Caption = "Buscar Tipo Pensión Afiliado a EPS"
        Else
          oTipo.sQuery = "select cod_Situacion_eps as Codigo, Des_Situacion_eps as Descripcion from rh_situacion_eps where flg_seleccionable='S' and flg_afiliado='N' and Des_Situacion_eps like '%" & txtDesSituacionEps & "%' order by descripcion"
          oTipo.Caption = "Buscar Tipo Pensión No Afiliado a EPS"
        End If
    End If
    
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
        txtCodSituacionEps.Text = codigo
        txtDesSituacionEps.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        If frmEps.Visible Then
            txtCodEps.SetFocus
        Else
            txtCodTipoTrabajador.SetFocus
        End If
    Else
        txtCodSituacionEps.Text = ""
        txtDesSituacionEps.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaTipoTrabajador(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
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
        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(codigo) <> "" Then
        txtCodTipoTrabajador.Text = codigo
        txtDesTipoTrabajador.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtEmail.SetFocus
    Else
        txtCodTipoTrabajador.Text = ""
        txtDesTipoTrabajador.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaEPS(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_eps as Codigo, Des_eps as Descripcion from rh_eps where cod_eps like '%" & txtCodEps & "%' order by codigo"
    Else
        oTipo.sQuery = "select cod_eps as Codigo, Des_eps as Descripcion from rh_eps where Des_eps like '%" & txtDesEps & "%' order by descripcion"
    End If
    
    oTipo.Caption = "Buscar EPS"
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
        txtCodEps.Text = codigo
        txtDesEps.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
         txtCodTipoTrabajador.SetFocus
    Else
        txtCodEps.Text = ""
        txtDesEps.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaRegimenPensionario(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Regimen_Pensionario as Codigo, Des_Regimen_Pensionario as Descripcion from rh_regimen_pensionario  where Cod_Regimen_Pensionario like '%" & txtCodRegPensi & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Regimen_Pensionario as Codigo, Des_Regimen_Pensionario as Descripcion from rh_regimen_pensionario where Des_Regimen_Pensionario like '%" & txtDesRegPensi & "%' order by descripcion"
    End If
    
    oTipo.Caption = "Buscar Regimen Pensionario"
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
        txtCodRegPensi.Text = codigo
        txtDesRegPensi.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtCodSituacionEps.SetFocus
    Else
        txtCodRegPensi.Text = ""
        txtDesRegPensi.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaNacionalidad(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_pais as Codigo, Descripcion as Descripcion from cn_paises where Cod_pais like '%" & txtCodNacionalidad & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_pais as Codigo, Descripcion as Descripcion from cn_paises where Descripcion like '%" & txtDesNacionalidad & "%' order by descripcion"
    End If
    
    oTipo.Caption = "Buscar Paises"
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
        txtCodNacionalidad.Text = codigo
        txtDesNacionalidad.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        '*********************
        Txt_Codcargo.SetFocus
'        Me.FunctButt1.SetFocus
        '*********************
    Else
        txtCodNacionalidad.Text = ""
        txtDesNacionalidad.Text = ""
    End If
    
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaSCTRSalud(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_sctr_salud as Codigo, Des_sctr_salud as Descripcion from RH_Tipo_SCTR_Salud where cod_sctr_salud<>0 and cod_sctr_salud like '%" & txtCodSctrSalud & "%' order by codigo"
    Else
        oTipo.sQuery = "select cod_sctr_salud as Codigo, Des_sctr_salud as Descripcion from RH_Tipo_SCTR_Salud where cod_sctr_salud<>0 and Des_sctr_salud like '%" & txtDesSctrSalud & "%' order by descripcion"
    End If
    
    oTipo.Caption = "Buscar SCTR Salud"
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
        txtCodSctrSalud.Text = codigo
        txtDesSctrSalud.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        If txtCodSctrSalud = "2" Then
            optAfiliadoEps.Value = True
        End If
        If txtCodSctrSalud = "1" Then
            optNoAfiliadoEps.Value = True
        End If
    Else
        txtCodSctrSalud.Text = ""
        txtDesSctrSalud.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing

End Sub

Public Sub BuscaSctrPension(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_sctr_pension as Codigo, Des_sctr_pension as Descripcion from RH_Tipo_SCTR_Pension where cod_sctr_pension<>0 and cod_sctr_pension like '%" & txtCodSctrPension & "%' order by codigo"
    Else
        oTipo.sQuery = "select cod_sctr_pension as Codigo, Des_sctr_pension as Descripcion from RH_Tipo_SCTR_Pension where cod_sctr_pension<>0 and Des_sctr_pension like '%" & txtDesSctrPension & "%' order by descripcion"
    End If
    
    oTipo.Caption = "Buscar SCTR Pension"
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
        txtCodSctrPension.Text = codigo
        txtDesSctrPension.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtCodSituacionEps.SetFocus
    Else
        txtCodSctrPension.Text = ""
        txtDesSctrPension.Text = ""
    End If
    
    Unload oTipo
    
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaTipoCuenta(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Tipo_Cuenta_Deposito as Codigo, Des_Cuenta_Deposito as Descripcion from rh_tipo_cuenta_deposito where Tipo_Cuenta_Deposito like '%" & txtCodTipoCuenta & "%' order by codigo"
    Else
        oTipo.sQuery = "select Tipo_Cuenta_Deposito as Codigo, Des_Cuenta_Deposito as Descripcion from rh_tipo_cuenta_deposito where Des_Cuenta_Deposito like '%" & txtDesTipoCuenta & "%' order by descripcion"
    End If
    
    oTipo.Caption = "Buscar Tipo de Cuenta"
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
        txtCodTipoCuenta.Text = codigo
        txtDesTipoCuenta.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        Txt_CodBanco_cts.SetFocus
    Else
        txtCodTipoCuenta.Text = ""
        txtDesTipoCuenta.Text = ""
    End If
    
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaTipoRemuneracion(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Tip_Remuneracion as Codigo, Des_Remuneracion as Descripcion from rh_tipo_remuneracion where Tip_Remuneracion like '%" & txtCodTipoRemuneracion & "%' order by codigo"
    Else
        oTipo.sQuery = "select Tip_Remuneracion as Codigo, Des_Remuneracion as Descripcion from rh_tipo_remuneracion where Des_Remuneracion like '%" & txtDesTipoRemuneracion & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Tipo de Remuneración"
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
        txtCodTipoRemuneracion.Text = codigo
        txtDesTipoRemuneracion.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        Cbo_Condicion.SetFocus
    Else
        txtCodTipoRemuneracion.Text = ""
        txtDesTipoRemuneracion.Text = ""
    End If
    
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaNivelEducativo(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Nivel_Educativo as Codigo, Des_Nivel_Educativo as Descripcion from rh_nivel_educativo where Cod_Nivel_Educativo like '%" & txtCodNivelEducativo & "%' And Flg_Activo = 'A' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Nivel_Educativo as Codigo, Des_Nivel_Educativo as Descripcion from rh_nivel_educativo where Des_Nivel_Educativo like '%" & txtDesNivelEducativo & "%' And Flg_Activo = 'A' order by descripcion"
    End If
    oTipo.Caption = "Buscar Nivel Educativo"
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
        txtCodNivelEducativo.Text = codigo
        txtDesNivelEducativo.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtCodModalidadContrato.SetFocus
    Else
        txtCodNivelEducativo.Text = ""
        txtDesNivelEducativo.Text = ""
    End If
    
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaModalidadContrato(Tipo As Integer)

Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Mod_Contrato as Codigo, Des_Modalidad as Descripcion from as_modalidadcontrato where flg_seleccionable='S' and Mod_Contrato like '%" & txtCodModalidadContrato & "%' order by codigo"
    Else
        oTipo.sQuery = "select Mod_Contrato as Codigo, Des_Modalidad as Descripcion from as_modalidadcontrato where flg_seleccionable='S' and Des_Modalidad like '%" & txtDesModalidadContrato & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Nivel Educativo"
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
        txtCodModalidadContrato.Text = codigo
        txtDesModalidadContrato.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        Me.dtpFec_Termino_Contrato.SetFocus '    txtTeleFijo.SetFocus
    Else
        txtCodModalidadContrato.Text = ""
        txtDesModalidadContrato.Text = ""
    End If
    
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing

End Sub

Public Sub BuscaVia(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Via as Codigo, Des_Via as Descripcion from tg_via where Cod_Via like '%" & txtCodVia & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Via as Codigo, Des_Via as Descripcion from tg_via where Des_Via like '%" & txtDesVia & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Tipo de Via"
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
        txtCodVia.Text = codigo
        txtDesVia.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtNombreVia.SetFocus
    Else
        txtCodVia.Text = ""
        txtDesVia.Text = ""
    End If
    
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaTipoZona(Tipo As Integer)

Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Zona as Codigo, Des_Zona as Descripcion from tg_zona where Cod_Zona like '%" & txtCodTipoZona & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Zona as Codigo, Des_Zona as Descripcion from tg_zona where Des_Zona like '%" & txtDesTipoZona & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Tipo de Zona"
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
        txtCodTipoZona.Text = codigo
        txtDesTipoZona.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtNombreZona.SetFocus
    Else
        txtCodTipoZona.Text = ""
        txtDesTipoZona.Text = ""
    
    End If
    
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub txtDesEps_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaEPS (2)
    End If
End Sub

Private Sub txtDesEstadoCivil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaEstadoCivil (2)
    End If
End Sub

Private Sub txtDesModalidadContrato_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaModalidadContrato (2)
    End If
End Sub

Private Sub txtDesNacionalidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaNacionalidad (2)
    End If
End Sub

Private Sub txtDesNivelEducativo_keyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaNivelEducativo (2)
    End If
End Sub

Private Sub txtDesPuesto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Busca_Puesto (2)
        'Busca_Centro_Costo
    End If
End Sub

Private Sub txtDesRegPensi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaRegimenPensionario (2)
    End If
End Sub

Private Sub txtDesSctrPension_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaSctrPension (2)
    End If
End Sub

Private Sub txtDesSctrSalud_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaSCTRSalud (2)
    End If
End Sub

Private Sub txtDesSituacionEps_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaSituacionEPS (2)
    End If
End Sub

Private Sub txtDesTipoCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoCuenta (2)
    End If
End Sub

Private Sub txtDesTipoPension_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoPension (2)
    End If
End Sub

Private Sub txtDesTipoRemuneracion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoRemuneracion (2)
    End If
End Sub

Private Sub txtDesTipoTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoTrabajador (2)
    End If
End Sub

Private Sub txtDesTipoZona_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaTipoZona (2)
    End If
End Sub

Private Sub txtDesVia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaVia (2)
    End If
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      txtCodDistritoMuni.SetFocus
      'Me.FunctButt1.SetFocus
    End If
End Sub

Private Sub txtInterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCodTipoZona.SetFocus
    End If
End Sub

Private Sub txtMontoCreVtaSaldo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtCodNacionalidad.SetFocus
    End If
End Sub

Private Sub txtNombreVia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtNumeroVia.SetFocus
    End If
End Sub

Private Sub txtNombreZona_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtReferencia.SetFocus
    End If
End Sub

Private Sub txtNumeroVia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtInterior.SetFocus
    End If
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCodDistritoDomicilio.SetFocus
    End If

End Sub

Public Sub BuscaEstadoCivil(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_EstadoCivil as Codigo, Des_EstadoCivil as Descripcion from rh_estado_civil where Cod_EstadoCivil like '%" & Me.txtCodEstadoCivil & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_EstadoCivil as Codigo, Des_EstadoCivil as Descripcion from rh_estado_civil where Des_EstadoCivil like '%" & Me.txtDesEstadoCivil & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Estado Civil"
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
        Me.txtCodEstadoCivil.Text = codigo
        Me.txtDesEstadoCivil.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        txtCodVia.SetFocus
    Else
        txtCodEstadoCivil.Text = ""
        txtDesEstadoCivil.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing

End Sub

Private Sub txtTeleCel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Me.txtTeleEmerg.SetFocus
    End If
End Sub

Private Sub txtTeleEmerg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Me.txtCodEstadoCivil.SetFocus
    End If
End Sub

Private Sub txtTeleFijo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Me.txtTeleCel.SetFocus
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
            Txt_TipoPs.SetFocus
            'SendKeys "{TAB}"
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
                                    
        Case 1, 2, 3:
                    Dim oTipo As New frmBusqGeneral3
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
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
                        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
                        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
                    End If
                    If codigo <> "" Then
                        Me.Txt_TipoPs = Trim(codigo)
                        Me.Txt_DesPs = Trim(Descripcion)
                        optMasculino.SetFocus
                    Else
                        Me.Txt_TipoPs = ""
                        Me.Txt_DesPs = ""
                    End If
                    Unload oTipo
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub


'********************************************************************************************************************************
'==> LINEA DE PRODUCCION
'********************************************************************************************************************************
Private Sub txtCodSector_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BuscaLineaDeProduccion
End Sub

Private Sub txtCodLinea_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then BuscaLineaDeProduccion
End Sub

Private Sub txtDescripcionLinea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BuscaLineaDeProduccion
End Sub

Private Sub BuscaLineaDeProduccion()
    If Len(Trim(Txt_centro.Text)) = 0 Then
        MsgBox "No ha ingresado un Centro de Costo para" & vbNewLine & "hacer la busqueda respectiva", vbExclamation, Empty
        Exit Sub
    End If
    
    Dim iRows As Long
    Dim rstAux As ADODB.Recordset
        
    strSQL = "TG_MUESTRA_LINEAS_PRODUCCION_CENTRO_COSTO '" & Txt_centro.Text & "'"
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodSector = rstAux!sector
            txtCodLinea = rstAux!Linea
            txtDescripcionLinea = rstAux!Descripcion
            If iRows = 1 Then
                txtCodSector = rstAux!sector
                txtCodLinea = rstAux!Linea
                txtDescripcionLinea = rstAux!Descripcion
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

'********************************************************************************************************************************
Private Sub TxtCodEstablecimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BuscaEstablecimiento(1)
        'Busca_Centro_Costo
    End If
End Sub

Private Sub TxtEstablecimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaEstablecimiento 2
        'Busca_Centro_Costo
    End If
End Sub

Public Sub BuscaEstablecimiento(Tipo As String)

    Dim oTipo As New frmBusqGeneral3
    Dim Rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Establecimiento as Codigo, Des_Establecimiento as Descripcion from rh_establecimientos where cod_fabrica = '" & Txtcod_Fabrica.Text & "' and Cod_Establecimiento like '%" & Trim(txtCodEstablecimiento.Text) & "%' order by Cod_Establecimiento"
        
    Else
        oTipo.sQuery = "select Cod_Establecimiento as Codigo, Des_Establecimiento as Descripcion from rh_establecimientos where cod_fabrica = '" & Txtcod_Fabrica.Text & "' and Des_Establecimiento like '%" & Trim(Txt_Descosto.Text) & "%' order by Cod_Establecimiento"
    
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
        FunctButt1.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub Busca_Area(Tipo As Integer)
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    
    Select Case Tipo
        Case 1:
                oTipo.sQuery = "SELECT RH_COD_AREA as 'Código', RH_DES_AREA as 'Descripción' FROM RH_CAP_AREA WHERE RH_COD_AREA LIKE '%" & Trim(txtCodArea.Text) & "%' ORDER BY RH_COD_AREA"
                'txtDesArea.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2
                oTipo.sQuery = "SELECT RH_COD_AREA as 'Código', RH_DES_AREA as 'Descripción' FROM RH_CAP_AREA WHERE RH_DES_AREA LIKE '%" & Trim(txtDesArea.Text) & "%' ORDER BY RH_COD_AREA"
    End Select

    Set oTipo.oParent = Me
    oTipo.Cargar_Datos
    oTipo.Show 1
    
    If codigo <> "" Then
        txtCodArea.Text = Trim(codigo)
        txtDesArea.Text = Trim(Descripcion)
        codigo = "": Descripcion = ""
    End If
    
    Set oTipo = Nothing
    Set Rs = Nothing
    'txtCodArea.SetFocus
End Sub

Public Sub Busca_Puesto(Tipo As Integer)
Dim oTipo As New frmBusqGeneral
Dim Rs As New ADODB.Recordset
                
    Select Case Tipo
        Case 1:
                oTipo.sQuery = "SELECT A.RH_COD_PUESTO as 'Código', A.RH_DES_PUESTO as 'Descripción' FROM RH_CAP_PUESTO A INNER JOIN RH_CAP_CUADRO_ASIGNACION B ON A.RH_COD_PUESTO = B.RH_COD_PUESTO " & _
                               "WHERE A.RH_COD_PUESTO LIKE '%" & Trim(txtCodPuesto.Text) & "%' AND B.RH_COD_AREA = '" & txtCodArea.Text & "' ORDER BY A.RH_COD_PUESTO"
        Case 2
                oTipo.sQuery = "SELECT A.RH_COD_PUESTO as 'Código', A.RH_DES_PUESTO as 'Descripción' FROM RH_CAP_PUESTO A INNER JOIN RH_CAP_CUADRO_ASIGNACION B ON A.RH_COD_PUESTO = B.RH_COD_PUESTO " & _
                               "WHERE A.RH_DES_PUESTO LIKE '%" & Trim(txtDesPuesto.Text) & "%' AND B.RH_COD_AREA = '" & txtCodArea.Text & "' ORDER BY A.RH_COD_PUESTO"
    End Select
                
    Set oTipo.oParent = Me
    oTipo.Cargar_Datos
    oTipo.Show 1

    If codigo <> "" Then
        txtCodPuesto.Text = Trim(codigo)
        txtDesPuesto.Text = Trim(Descripcion)
        codigo = "": Descripcion = ""
    End If

    Set oTipo = Nothing
    Set Rs = Nothing
    'txtCodPuesto.SetFocus
End Sub
Public Sub BuscaPlanta(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    oTipo.Caption = "Buscar Planta"
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Planta as Codigo, Des_Planta as Descripcion from rh_Planta where Cod_Planta like '%" & TxtCod_Planta & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Planta as Codigo, Des_Planta as Descripcion from rh_Planta where Des_Planta like '%" & TxtDes_Planta & "%' order by descripcion"
    End If
    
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
        TxtCod_Planta.Text = codigo
        TxtDes_Planta.Text = Descripcion
        
        codigo = "": Descripcion = ""
    Else
        TxtCod_Planta.Text = ""
        TxtDes_Planta.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

