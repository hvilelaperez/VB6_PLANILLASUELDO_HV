VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmNuevoTrabajador 
   Caption         =   "Form1"
   ClientHeight    =   10575
   ClientLeft      =   270
   ClientTop       =   330
   ClientWidth     =   14745
   LinkTopic       =   "Form1"
   ScaleHeight     =   10575
   ScaleWidth      =   14745
   Begin VB.Frame B 
      Height          =   10575
      Left            =   0
      TabIndex        =   122
      Top             =   -120
      Width           =   14655
      Begin VB.TextBox txtCodTrabajador 
         Height          =   285
         Left            =   10560
         MaxLength       =   4
         TabIndex        =   211
         Top             =   120
         Width           =   735
      End
      Begin VB.Frame Frame27 
         Caption         =   "&L"
         Height          =   495
         Left            =   3930
         TabIndex        =   207
         Top             =   9990
         Width           =   6735
         Begin VB.TextBox txtCodEstablecimiento 
            Height          =   285
            Left            =   1320
            TabIndex        =   209
            Top             =   140
            Width           =   855
         End
         Begin VB.TextBox txtEstablecimiento 
            Height          =   285
            Left            =   2280
            TabIndex        =   208
            Top             =   140
            Width           =   4185
         End
         Begin VB.Label Label62 
            AutoSize        =   -1  'True
            Caption         =   "Establecimiento"
            Height          =   195
            Left            =   60
            TabIndex        =   210
            Top             =   165
            Width           =   1110
         End
      End
      Begin VB.Frame famLineaDeProduccion 
         BorderStyle     =   0  'None
         Height          =   1170
         Left            =   10920
         TabIndex        =   199
         Top             =   6400
         Width           =   3615
         Begin VB.TextBox txtCodSector 
            Height          =   285
            Left            =   720
            TabIndex        =   202
            Top             =   300
            Width           =   975
         End
         Begin VB.TextBox txtCodLinea 
            Height          =   285
            Left            =   2520
            TabIndex        =   201
            Top             =   300
            Width           =   975
         End
         Begin VB.TextBox txtDescripcionLinea 
            Height          =   285
            Left            =   120
            TabIndex        =   200
            Top             =   800
            Width           =   3375
         End
         Begin VB.Label Label61 
            AutoSize        =   -1  'True
            Caption         =   "Linea de Produccion"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   0
            TabIndex        =   206
            Top             =   -50
            Width           =   1680
         End
         Begin VB.Label Label60 
            AutoSize        =   -1  'True
            Caption         =   "Sector"
            Height          =   195
            Left            =   120
            TabIndex        =   205
            Top             =   330
            Width           =   465
         End
         Begin VB.Label Label59 
            AutoSize        =   -1  'True
            Caption         =   "Linea"
            Height          =   195
            Left            =   2040
            TabIndex        =   204
            Top             =   330
            Width           =   390
         End
         Begin VB.Label Label58 
            AutoSize        =   -1  'True
            Caption         =   "Descripión"
            Height          =   195
            Left            =   120
            TabIndex        =   203
            Top             =   600
            Width           =   750
         End
         Begin VB.Shape Shape1 
            BorderWidth     =   2
            Height          =   975
            Left            =   15
            Top             =   195
            Width           =   3585
         End
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Salir"
         Height          =   495
         Left            =   12720
         TabIndex        =   121
         Top             =   10020
         Width           =   1095
      End
      Begin VB.TextBox txt_ApTrabajador 
         Height          =   285
         Left            =   1560
         MaxLength       =   20
         TabIndex        =   6
         Top             =   480
         Width           =   3135
      End
      Begin VB.TextBox txt_AmTrabajador 
         Height          =   285
         Left            =   6240
         MaxLength       =   20
         TabIndex        =   7
         Top             =   480
         Width           =   2535
      End
      Begin VB.TextBox txt_NoTrabajador 
         Height          =   285
         Left            =   10080
         MaxLength       =   40
         TabIndex        =   8
         Top             =   480
         Width           =   3615
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Top             =   120
         Width           =   1545
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   0
         Top             =   120
         Width           =   585
      End
      Begin VB.TextBox Txt_TipoPs 
         Height          =   285
         Left            =   4800
         TabIndex        =   2
         Top             =   120
         Width           =   735
      End
      Begin VB.TextBox Txt_DesPs 
         Height          =   285
         Left            =   5520
         TabIndex        =   3
         Top             =   120
         Width           =   3375
      End
      Begin VB.TextBox Txt_Numero 
         Height          =   285
         Left            =   4170
         TabIndex        =   11
         Top             =   900
         Width           =   1935
      End
      Begin VB.TextBox Txt_Documento 
         Height          =   285
         Left            =   2520
         TabIndex        =   10
         Top             =   900
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1920
         TabIndex        =   9
         Top             =   900
         Width           =   615
      End
      Begin VB.Frame Fra_Sistema 
         Caption         =   "&A"
         Height          =   500
         Left            =   240
         TabIndex        =   49
         Top             =   3850
         Width           =   4695
         Begin VB.OptionButton Opt_Snp 
            Caption         =   "Snp"
            Height          =   195
            Left            =   2880
            TabIndex        =   51
            Top             =   200
            Width           =   975
         End
         Begin VB.OptionButton Opt_Afp 
            Caption         =   "Afp"
            Height          =   210
            Left            =   2040
            TabIndex        =   50
            Top             =   200
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.Label Label39 
            Caption         =   "Sistema De &Pensiones"
            Height          =   255
            Left            =   120
            TabIndex        =   186
            Top             =   200
            Width           =   1815
         End
      End
      Begin VB.Frame Fra_Cuspp 
         Height          =   500
         Left            =   5040
         TabIndex        =   183
         Top             =   3850
         Width           =   9495
         Begin VB.TextBox Txt_Cuspp 
            Height          =   285
            Left            =   825
            TabIndex        =   52
            Top             =   120
            Width           =   1455
         End
         Begin VB.TextBox Txt_Codigo 
            Height          =   285
            Left            =   3120
            MaxLength       =   3
            TabIndex        =   53
            Top             =   120
            Width           =   855
         End
         Begin VB.TextBox txtDescripcion 
            Height          =   285
            Left            =   3960
            TabIndex        =   54
            Top             =   120
            Width           =   2775
         End
         Begin MSComCtl2.DTPicker DTPFechaAfp 
            Height          =   315
            Left            =   7080
            TabIndex        =   55
            Top             =   120
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   22609921
            CurrentDate     =   39041
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Cuspp"
            Height          =   195
            Left            =   120
            TabIndex        =   185
            Top             =   160
            Width           =   450
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Afp"
            Height          =   195
            Left            =   2850
            TabIndex        =   184
            Top             =   160
            Width           =   240
         End
      End
      Begin VB.Frame Frame1 
         Height          =   560
         Left            =   240
         TabIndex        =   181
         Top             =   5240
         Width           =   5280
         Begin VB.ComboBox Cbo_Categoria 
            Height          =   315
            Left            =   1440
            TabIndex        =   65
            Top             =   200
            Width           =   3135
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   195
            Left            =   4725
            TabIndex        =   66
            Top             =   240
            Width           =   270
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Categoria"
            Height          =   195
            Left            =   120
            TabIndex        =   182
            Top             =   240
            Width           =   675
         End
      End
      Begin VB.TextBox Txt_Autogenerado 
         Height          =   285
         Left            =   1680
         TabIndex        =   28
         Top             =   2280
         Width           =   2895
      End
      Begin VB.Frame Frame3 
         Height          =   560
         Left            =   4920
         TabIndex        =   179
         Top             =   5790
         Width           =   3855
         Begin VB.TextBox Txt_Adelanto_Quincena 
            Height          =   285
            Left            =   1440
            TabIndex        =   74
            Top             =   200
            Width           =   1095
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Quincena"
            Height          =   195
            Left            =   120
            TabIndex        =   180
            Top             =   240
            Width           =   690
         End
      End
      Begin VB.Frame Frame4 
         Height          =   560
         Left            =   240
         TabIndex        =   177
         Top             =   5790
         Width           =   4680
         Begin VB.ComboBox Cbo_Condicion 
            Height          =   315
            Left            =   1440
            TabIndex        =   73
            Top             =   180
            Width           =   3135
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Condicion:"
            Height          =   195
            Left            =   120
            TabIndex        =   178
            Top             =   240
            Width           =   750
         End
      End
      Begin VB.CheckBox Chk_Familia 
         Caption         =   "Asig. Familiar"
         Height          =   255
         Left            =   4680
         TabIndex        =   29
         Top             =   2280
         Width           =   1215
      End
      Begin VB.OptionButton optMasculino 
         Caption         =   "Masculino"
         Height          =   240
         Left            =   12030
         TabIndex        =   4
         Top             =   180
         Width           =   1200
      End
      Begin VB.OptionButton optFemenino 
         Caption         =   "Femenino"
         Height          =   240
         Left            =   13350
         TabIndex        =   5
         Top             =   180
         Width           =   1200
      End
      Begin VB.Frame Frame5 
         Height          =   560
         Left            =   9000
         TabIndex        =   175
         Top             =   5820
         Width           =   5535
         Begin VB.TextBox txtCodClaseTrabajador 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1560
            TabIndex        =   75
            Top             =   210
            Width           =   375
         End
         Begin VB.TextBox txtDesClaseTrabajador 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2040
            TabIndex        =   76
            Top             =   210
            Width           =   3015
         End
         Begin VB.Label Label20 
            Caption         =   "Clase Trabajador"
            Height          =   255
            Left            =   120
            TabIndex        =   176
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "&G"
         Height          =   560
         Left            =   240
         TabIndex        =   90
         Top             =   7560
         Width           =   3135
         Begin VB.OptionButton optTrabajadorPensionista 
            Caption         =   "Si"
            Height          =   375
            Left            =   1800
            TabIndex        =   91
            Top             =   120
            Width           =   615
         End
         Begin VB.OptionButton optNoTrabajadorPensionista 
            Caption         =   "No"
            Height          =   375
            Left            =   2400
            TabIndex        =   92
            Top             =   120
            Width           =   615
         End
         Begin VB.Label Label21 
            Caption         =   "Trabajador-Pensionista "
            Height          =   255
            Left            =   120
            TabIndex        =   174
            Top             =   240
            Width           =   1815
         End
      End
      Begin VB.Frame frmTipoPension 
         Height          =   560
         Left            =   3480
         TabIndex        =   172
         Top             =   7560
         Width           =   5415
         Begin VB.TextBox txtDesTipoPension 
            Height          =   285
            Left            =   1920
            TabIndex        =   94
            Top             =   210
            Width           =   3375
         End
         Begin VB.TextBox txtCodTipoPension 
            Height          =   285
            Left            =   1440
            TabIndex        =   93
            Top             =   210
            Width           =   375
         End
         Begin VB.Label Label22 
            Caption         =   "Tipo de Pensión"
            Height          =   255
            Left            =   120
            TabIndex        =   173
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "&H"
         Height          =   560
         Left            =   240
         TabIndex        =   97
         Top             =   8120
         Width           =   3135
         Begin VB.OptionButton optNoAfiliadoEps 
            Caption         =   "No"
            Height          =   375
            Left            =   2400
            TabIndex        =   99
            Top             =   120
            Width           =   615
         End
         Begin VB.OptionButton optAfiliadoEps 
            Caption         =   "Si"
            Height          =   375
            Left            =   1800
            TabIndex        =   98
            Top             =   120
            Width           =   615
         End
         Begin VB.Label Label23 
            Caption         =   "Es Afiliado EPS"
            Height          =   255
            Left            =   120
            TabIndex        =   171
            Top             =   240
            Width           =   1815
         End
      End
      Begin VB.Frame frmSituacionEps 
         Height          =   560
         Left            =   3480
         TabIndex        =   169
         Top             =   8120
         Width           =   5415
         Begin VB.TextBox txtCodSituacionEps 
            Height          =   285
            Left            =   1440
            TabIndex        =   100
            Top             =   210
            Width           =   375
         End
         Begin VB.TextBox txtDesSituacionEps 
            Height          =   285
            Left            =   1920
            TabIndex        =   101
            Top             =   210
            Width           =   3375
         End
         Begin VB.Label lblSituacion 
            Caption         =   "Situación EPS"
            Height          =   255
            Left            =   120
            TabIndex        =   170
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "&T"
         Height          =   615
         Left            =   240
         TabIndex        =   104
         Top             =   9320
         Width           =   8655
         Begin VB.TextBox txtDesTipoTrabajador 
            Height          =   285
            Left            =   1920
            TabIndex        =   106
            Top             =   210
            Width           =   6615
         End
         Begin VB.TextBox txtCodTipoTrabajador 
            Height          =   285
            Left            =   1440
            TabIndex        =   105
            Top             =   210
            Width           =   375
         End
         Begin VB.Label Label24 
            Caption         =   "Tipo Trabajador"
            Height          =   255
            Left            =   120
            TabIndex        =   168
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame frmEps 
         Height          =   615
         Left            =   240
         TabIndex        =   166
         Top             =   8680
         Width           =   8655
         Begin VB.TextBox txtCodEps 
            Height          =   285
            Left            =   1440
            TabIndex        =   102
            Top             =   210
            Width           =   375
         End
         Begin VB.TextBox txtDesEps 
            Height          =   285
            Left            =   1920
            TabIndex        =   103
            Top             =   210
            Width           =   6615
         End
         Begin VB.Label Label25 
            Caption         =   "EPS"
            Height          =   255
            Left            =   120
            TabIndex        =   167
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame frmRegimenPensionario 
         Height          =   560
         Left            =   9000
         TabIndex        =   164
         Top             =   7560
         Width           =   5535
         Begin VB.TextBox txtCodRegPensi 
            Height          =   285
            Left            =   1560
            TabIndex        =   95
            Top             =   210
            Width           =   375
         End
         Begin VB.TextBox txtDesRegPensi 
            Height          =   285
            Left            =   2040
            TabIndex        =   96
            Top             =   210
            Width           =   3015
         End
         Begin VB.Label Label27 
            Caption         =   "Reg Pensionario"
            Height          =   255
            Left            =   120
            TabIndex        =   165
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame13 
         Caption         =   "&E"
         Height          =   560
         Left            =   240
         TabIndex        =   85
         Top             =   6980
         Width           =   3135
         Begin VB.OptionButton optSiSCTRPension 
            Caption         =   "Si"
            Height          =   195
            Left            =   1800
            TabIndex        =   86
            Top             =   240
            Width           =   495
         End
         Begin VB.OptionButton optNoSCTRPension 
            Caption         =   "No"
            Height          =   195
            Left            =   2400
            TabIndex        =   87
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label29 
            Caption         =   "SCTR Pensión"
            Height          =   255
            Left            =   120
            TabIndex        =   163
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame14 
         Height          =   600
         Left            =   9000
         TabIndex        =   117
         Top             =   9360
         Width           =   5535
         Begin VB.TextBox txtCodNacionalidad 
            Height          =   285
            Left            =   1200
            TabIndex        =   118
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox txtDesNacionalidad 
            Height          =   285
            Left            =   1560
            TabIndex        =   119
            Top             =   240
            Width           =   3495
         End
         Begin VB.Label Label30 
            Caption         =   "Nacionalidad"
            Height          =   255
            Left            =   120
            TabIndex        =   162
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame15 
         Caption         =   "&I"
         Height          =   615
         Left            =   9000
         TabIndex        =   112
         Top             =   8680
         Width           =   1935
         Begin VB.OptionButton optNoDiscapasitado 
            Caption         =   "No"
            Height          =   255
            Left            =   1080
            TabIndex        =   114
            Top             =   315
            Width           =   615
         End
         Begin VB.OptionButton optSiDiscapasitado 
            Caption         =   "Si"
            Height          =   255
            Left            =   240
            TabIndex        =   113
            Top             =   315
            Width           =   735
         End
         Begin VB.Label Label31 
            Caption         =   "Discapasitado"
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
            Left            =   360
            TabIndex        =   161
            Top             =   120
            Width           =   1335
         End
      End
      Begin VB.Frame Frame16 
         Caption         =   "&M"
         Height          =   615
         Left            =   240
         TabIndex        =   107
         Top             =   9920
         Width           =   3645
         Begin VB.TextBox txtEmail 
            Height          =   285
            Left            =   690
            TabIndex        =   108
            Top             =   240
            Width           =   2775
         End
         Begin VB.Label Label32 
            Caption         =   "Email"
            Height          =   255
            Left            =   120
            TabIndex        =   160
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame frmSctrSalud 
         Height          =   560
         Left            =   3480
         TabIndex        =   158
         Top             =   6360
         Width           =   5415
         Begin VB.TextBox txtCodSctrSalud 
            Height          =   285
            Left            =   1440
            TabIndex        =   80
            Top             =   210
            Width           =   375
         End
         Begin VB.TextBox txtDesSctrSalud 
            Height          =   285
            Left            =   1920
            TabIndex        =   81
            Top             =   210
            Width           =   3375
         End
         Begin VB.Label lblEsSalud 
            Caption         =   "SCTR Salud"
            Height          =   255
            Left            =   120
            TabIndex        =   159
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame19 
         Caption         =   "&C"
         Height          =   560
         Left            =   240
         TabIndex        =   77
         Top             =   6360
         Width           =   3135
         Begin VB.OptionButton optNoSctrSalud 
            Caption         =   "No"
            Height          =   375
            Left            =   2400
            TabIndex        =   79
            Top             =   120
            Width           =   615
         End
         Begin VB.OptionButton optSiSctrSalud 
            Caption         =   "Si"
            Height          =   375
            Left            =   1800
            TabIndex        =   78
            Top             =   120
            Width           =   495
         End
         Begin VB.Label Label35 
            Caption         =   "SCTR Salud"
            Height          =   255
            Left            =   120
            TabIndex        =   157
            Top             =   240
            Width           =   1815
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "&D"
         Height          =   570
         Left            =   9000
         TabIndex        =   82
         Top             =   6360
         Width           =   1815
         Begin VB.OptionButton optEsSaludVida 
            Caption         =   "Si"
            Height          =   165
            Left            =   120
            TabIndex        =   83
            Top             =   360
            Width           =   735
         End
         Begin VB.OptionButton optNoEsSaludVida 
            Caption         =   "No"
            Height          =   195
            Left            =   840
            TabIndex        =   84
            Top             =   360
            Width           =   615
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            Caption         =   "ESSALUD VIda"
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
            TabIndex        =   156
            Top             =   120
            Width           =   1320
         End
      End
      Begin VB.Frame frmSctrPension 
         Height          =   560
         Left            =   3480
         TabIndex        =   154
         Top             =   6960
         Width           =   5415
         Begin VB.TextBox txtDesSctrPension 
            Height          =   285
            Left            =   1920
            TabIndex        =   89
            Top             =   210
            Width           =   3375
         End
         Begin VB.TextBox txtCodSctrPension 
            Height          =   285
            Left            =   1440
            TabIndex        =   88
            Top             =   210
            Width           =   375
         End
         Begin VB.Label lblSctrPension 
            Caption         =   "SCTR Pensión"
            Height          =   255
            Left            =   120
            TabIndex        =   155
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame12 
         Height          =   945
         Left            =   240
         TabIndex        =   147
         Top             =   4310
         Width           =   14295
         Begin VB.ComboBox Cbo_Moneda 
            Height          =   315
            Left            =   9960
            TabIndex        =   64
            Top             =   560
            Width           =   2535
         End
         Begin VB.TextBox Txt_Cuenta_cts 
            Height          =   285
            Left            =   5040
            TabIndex        =   63
            Top             =   560
            Width           =   3135
         End
         Begin VB.TextBox Txt_Banco_cts 
            Height          =   285
            Left            =   2400
            TabIndex        =   62
            Top             =   560
            Width           =   1695
         End
         Begin VB.TextBox Txt_CodBanco_cts 
            Height          =   285
            Left            =   1560
            TabIndex        =   61
            Top             =   560
            Width           =   855
         End
         Begin VB.TextBox Txt_CodBanco 
            Height          =   285
            Left            =   1560
            TabIndex        =   56
            Top             =   200
            Width           =   855
         End
         Begin VB.TextBox Txt_Banco 
            Height          =   285
            Left            =   2400
            TabIndex        =   57
            Top             =   200
            Width           =   1695
         End
         Begin VB.TextBox Txt_Cuenta 
            Height          =   285
            Left            =   5040
            TabIndex        =   58
            Top             =   200
            Width           =   3135
         End
         Begin VB.TextBox txtDesTipoCuenta 
            Height          =   285
            Left            =   10440
            TabIndex        =   60
            Top             =   200
            Width           =   3015
         End
         Begin VB.TextBox txtCodTipoCuenta 
            Height          =   285
            Left            =   9960
            TabIndex        =   59
            Top             =   200
            Width           =   375
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Moneda"
            Height          =   195
            Left            =   9120
            TabIndex        =   153
            Top             =   600
            Width           =   585
         End
         Begin VB.Label Label33 
            AutoSize        =   -1  'True
            Caption         =   "Cuenta Cts:"
            Height          =   195
            Left            =   4200
            TabIndex        =   152
            Top             =   600
            Width           =   825
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            Caption         =   "Banco Deposito Cts"
            Height          =   195
            Left            =   120
            TabIndex        =   151
            Top             =   600
            Width           =   1410
         End
         Begin VB.Label Label36 
            AutoSize        =   -1  'True
            Caption         =   "Banco Deposito"
            Height          =   195
            Left            =   120
            TabIndex        =   150
            Top             =   240
            Width           =   1140
         End
         Begin VB.Label Label37 
            AutoSize        =   -1  'True
            Caption         =   "Cuenta:"
            Height          =   195
            Left            =   4200
            TabIndex        =   149
            Top             =   240
            Width           =   555
         End
         Begin VB.Label Label5 
            Caption         =   "Tipo de Cuenta Depo"
            Height          =   255
            Left            =   8280
            TabIndex        =   148
            Top             =   240
            Width           =   1695
         End
      End
      Begin VB.Frame Frame17 
         Caption         =   "&Q"
         Height          =   615
         Left            =   9000
         TabIndex        =   70
         Top             =   5220
         Width           =   5535
         Begin VB.TextBox txtDesTipoRemuneracion 
            Height          =   285
            Left            =   2040
            TabIndex        =   72
            Top             =   210
            Width           =   3015
         End
         Begin VB.TextBox txtCodTipoRemuneracion 
            Height          =   285
            Left            =   1560
            TabIndex        =   71
            Top             =   210
            Width           =   375
         End
         Begin VB.Label Label6 
            Caption         =   "Tipo Remuneración"
            Height          =   255
            Left            =   120
            TabIndex        =   146
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame Frame18 
         Caption         =   "&F"
         Height          =   615
         Left            =   9000
         TabIndex        =   142
         Top             =   6960
         Width           =   1815
         Begin VB.OptionButton optSiSindicalizado 
            Caption         =   "Si"
            Height          =   255
            Left            =   120
            TabIndex        =   144
            Top             =   325
            Width           =   735
         End
         Begin VB.OptionButton optNoSindicalizado 
            Caption         =   "No"
            Height          =   255
            Left            =   840
            TabIndex        =   143
            Top             =   325
            Width           =   615
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Sindicalizado"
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
            TabIndex        =   145
            Top             =   120
            Width           =   1140
         End
      End
      Begin VB.Frame Frame20 
         Caption         =   "&P"
         Height          =   560
         Left            =   9000
         TabIndex        =   109
         Top             =   8100
         Width           =   5535
         Begin VB.TextBox txtDesDistritoMuni 
            Height          =   285
            Left            =   2280
            TabIndex        =   111
            Top             =   210
            Width           =   2775
         End
         Begin VB.TextBox txtCodDistritoMuni 
            Height          =   285
            Left            =   1560
            TabIndex        =   110
            Top             =   210
            Width           =   735
         End
         Begin VB.Label Label12 
            Caption         =   "Muni Ins Part Naci"
            Height          =   255
            Left            =   120
            TabIndex        =   141
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame21 
         Caption         =   "&N"
         Height          =   560
         Left            =   8160
         TabIndex        =   22
         Top             =   1080
         Width           =   6375
         Begin VB.TextBox txtCodNivelEducativo 
            Height          =   285
            Left            =   1560
            TabIndex        =   23
            Top             =   210
            Width           =   375
         End
         Begin VB.TextBox txtDesNivelEducativo 
            Height          =   285
            Left            =   2040
            TabIndex        =   24
            Top             =   210
            Width           =   3855
         End
         Begin VB.Label Label13 
            Caption         =   "Nivel Educativo"
            Height          =   255
            Left            =   120
            TabIndex        =   140
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame22 
         Caption         =   "&O"
         Height          =   560
         Left            =   8160
         TabIndex        =   25
         Top             =   1610
         Width           =   6375
         Begin VB.TextBox txtDesModalidadContrato 
            Height          =   285
            Left            =   2040
            TabIndex        =   27
            Top             =   210
            Width           =   3855
         End
         Begin VB.TextBox txtCodModalidadContrato 
            Height          =   285
            Left            =   1560
            TabIndex        =   26
            Top             =   210
            Width           =   375
         End
         Begin VB.Label Label38 
            Caption         =   "Modalidad Contrato"
            Height          =   255
            Left            =   120
            TabIndex        =   139
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame23 
         Caption         =   "&X"
         Height          =   1280
         Left            =   240
         TabIndex        =   37
         Top             =   2600
         Width           =   14295
         Begin VB.TextBox txtDesVia 
            Height          =   285
            Left            =   2040
            TabIndex        =   39
            Top             =   220
            Width           =   2055
         End
         Begin VB.TextBox txtCodVia 
            Height          =   285
            Left            =   1560
            TabIndex        =   38
            Top             =   220
            Width           =   375
         End
         Begin VB.TextBox txtNombreVia 
            Height          =   285
            Left            =   5640
            MaxLength       =   50
            TabIndex        =   40
            Top             =   220
            Width           =   3255
         End
         Begin VB.TextBox txtInterior 
            Height          =   285
            Left            =   12600
            MaxLength       =   4
            TabIndex        =   42
            Top             =   220
            Width           =   1215
         End
         Begin VB.TextBox txtCodTipoZona 
            Height          =   285
            Left            =   1560
            TabIndex        =   43
            Top             =   580
            Width           =   375
         End
         Begin VB.TextBox txtDesTipoZona 
            Height          =   285
            Left            =   2040
            TabIndex        =   44
            Top             =   580
            Width           =   2055
         End
         Begin VB.TextBox txtNombreZona 
            Height          =   285
            Left            =   5640
            MaxLength       =   20
            TabIndex        =   45
            Top             =   600
            Width           =   3255
         End
         Begin VB.TextBox txtReferencia 
            Height          =   285
            Left            =   10080
            MaxLength       =   40
            TabIndex        =   46
            Top             =   580
            Width           =   3735
         End
         Begin VB.TextBox txtCodDistritoDomicilio 
            Height          =   285
            Left            =   1560
            TabIndex        =   47
            Top             =   940
            Width           =   735
         End
         Begin VB.TextBox txtDesDistritoDomicilio 
            Height          =   285
            Left            =   2280
            TabIndex        =   48
            Top             =   940
            Width           =   2775
         End
         Begin VB.TextBox txtNumeroVia 
            Height          =   285
            Left            =   10440
            MaxLength       =   4
            TabIndex        =   41
            Top             =   220
            Width           =   1215
         End
         Begin VB.Label Label40 
            Caption         =   "Tipo de Via"
            Height          =   255
            Left            =   120
            TabIndex        =   138
            Top             =   220
            Width           =   1455
         End
         Begin VB.Label Label41 
            Caption         =   "Nombre de Via"
            Height          =   255
            Left            =   4320
            TabIndex        =   137
            Top             =   220
            Width           =   1455
         End
         Begin VB.Label Label42 
            Caption         =   "Interior"
            Height          =   255
            Left            =   12000
            TabIndex        =   136
            Top             =   220
            Width           =   615
         End
         Begin VB.Label Label43 
            Caption         =   "Tipo de Zona"
            Height          =   255
            Left            =   120
            TabIndex        =   135
            Top             =   580
            Width           =   1095
         End
         Begin VB.Label Label44 
            Caption         =   "Nombre de Zona"
            Height          =   255
            Left            =   4320
            TabIndex        =   134
            Top             =   580
            Width           =   1455
         End
         Begin VB.Label Re 
            Caption         =   "Referencia"
            Height          =   255
            Left            =   9240
            TabIndex        =   133
            Top             =   580
            Width           =   855
         End
         Begin VB.Label Label45 
            Caption         =   "Distrito"
            Height          =   255
            Left            =   120
            TabIndex        =   132
            Top             =   970
            Width           =   1335
         End
         Begin VB.Label Label46 
            Caption         =   "Numero de Via"
            Height          =   255
            Left            =   9240
            TabIndex        =   131
            Top             =   220
            Width           =   1095
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "&B"
         Height          =   560
         Left            =   5640
         TabIndex        =   67
         Top             =   5250
         Width           =   1935
         Begin VB.OptionButton Option2 
            Caption         =   "No"
            Height          =   225
            Left            =   840
            TabIndex        =   69
            Top             =   280
            Width           =   585
         End
         Begin VB.OptionButton Option1 
            Caption         =   "Si"
            Height          =   195
            Left            =   240
            TabIndex        =   68
            Top             =   280
            Width           =   600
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
            Left            =   360
            TabIndex        =   130
            Top             =   120
            Width           =   1335
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "&Z"
         Height          =   615
         Left            =   11040
         TabIndex        =   115
         Top             =   8680
         Width           =   3495
         Begin VB.TextBox txtMontoCreVtaSaldo 
            Height          =   285
            Left            =   1920
            TabIndex        =   116
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label Label19 
            Caption         =   "Monto Credito Vta Saldo"
            Height          =   255
            Left            =   120
            TabIndex        =   129
            Top             =   240
            Width           =   1815
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "&R"
         Height          =   495
         Left            =   240
         TabIndex        =   15
         Top             =   1640
         Width           =   6735
         Begin VB.CommandButton cmdBuscarCargo 
            Caption         =   "..."
            Height          =   285
            Left            =   6360
            TabIndex        =   18
            Tag             =   "..."
            Top             =   150
            Width           =   300
         End
         Begin VB.TextBox Txt_Cargo 
            Height          =   285
            Left            =   2280
            TabIndex        =   17
            Top             =   140
            Width           =   3975
         End
         Begin VB.TextBox Txt_Codcargo 
            Height          =   285
            Left            =   1320
            TabIndex        =   16
            Top             =   140
            Width           =   855
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Cargo"
            Height          =   195
            Left            =   360
            TabIndex        =   128
            Top             =   160
            Width           =   420
         End
      End
      Begin VB.Frame Frame24 
         Caption         =   "&S"
         Height          =   495
         Left            =   240
         TabIndex        =   12
         Top             =   1160
         Width           =   6735
         Begin VB.TextBox Txt_centro 
            Height          =   285
            Left            =   1680
            TabIndex        =   13
            Top             =   140
            Width           =   1125
         End
         Begin VB.TextBox Txt_Descosto 
            Height          =   285
            Left            =   2880
            TabIndex        =   14
            Top             =   140
            Width           =   3615
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Centro Costo"
            Height          =   195
            Left            =   360
            TabIndex        =   127
            Top             =   160
            Width           =   915
         End
      End
      Begin VB.Frame Frame25 
         Caption         =   "&U"
         Height          =   495
         Left            =   6000
         TabIndex        =   30
         Top             =   2120
         Width           =   5175
         Begin VB.TextBox txtTeleEmerg 
            Height          =   285
            Left            =   3960
            TabIndex        =   33
            Top             =   160
            Width           =   1095
         End
         Begin VB.TextBox txtTeleCel 
            Height          =   285
            Left            =   2280
            TabIndex        =   32
            Top             =   160
            Width           =   1095
         End
         Begin VB.TextBox txtTeleFijo 
            Height          =   285
            Left            =   840
            TabIndex        =   31
            Top             =   160
            Width           =   975
         End
         Begin VB.Label Label51 
            Caption         =   "Emerg"
            Height          =   255
            Left            =   3480
            TabIndex        =   126
            Top             =   165
            Width           =   495
         End
         Begin VB.Label Label48 
            Caption         =   "Tel. Fijo"
            Height          =   255
            Left            =   240
            TabIndex        =   125
            Top             =   165
            Width           =   615
         End
         Begin VB.Label Label50 
            Caption         =   "Cel"
            Height          =   255
            Left            =   1920
            TabIndex        =   124
            Top             =   165
            Width           =   375
         End
      End
      Begin VB.Frame Frame26 
         Caption         =   "&V"
         Height          =   495
         Left            =   11280
         TabIndex        =   34
         Top             =   2120
         Width           =   3255
         Begin VB.TextBox txtDesEstadoCivil 
            Height          =   285
            Left            =   1200
            TabIndex        =   36
            Top             =   160
            Width           =   1575
         End
         Begin VB.TextBox txtCodEstadoCivil 
            Height          =   285
            Left            =   840
            TabIndex        =   35
            Top             =   160
            Width           =   375
         End
         Begin VB.Label Label49 
            Caption         =   "Est. Civil"
            Height          =   255
            Left            =   120
            TabIndex        =   123
            Top             =   200
            Width           =   615
         End
      End
      Begin MSComCtl2.DTPicker dtpFechaNacimiento 
         Height          =   285
         Left            =   8160
         TabIndex        =   19
         Top             =   795
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   22609921
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFechaIngreso 
         Height          =   285
         Left            =   10440
         TabIndex        =   20
         Top             =   795
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   22609921
         CurrentDate     =   38785
      End
      Begin MSComCtl2.DTPicker dtpFechaCese 
         Height          =   285
         Left            =   12720
         TabIndex        =   21
         Top             =   795
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   22609921
         CurrentDate     =   38785
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   11520
         TabIndex        =   120
         Top             =   10012
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~GRABAR~Verdadero~Verdadero~Grabar~0~0~1~~0~Falso~Falso~Grabar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label63 
         AutoSize        =   -1  'True
         Caption         =   "Cod Trabajador"
         Height          =   195
         Left            =   9240
         TabIndex        =   212
         Top             =   165
         Width           =   1095
      End
      Begin VB.Label Label57 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Nac."
         Height          =   195
         Left            =   7440
         TabIndex        =   198
         Top             =   840
         Width           =   705
      End
      Begin VB.Label Label56 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Ing."
         Height          =   195
         Left            =   9720
         TabIndex        =   197
         Top             =   840
         Width           =   630
      End
      Begin VB.Label Label55 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Cese."
         Height          =   195
         Left            =   11880
         TabIndex        =   196
         Top             =   840
         Width           =   765
      End
      Begin VB.Label Label53 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Paterno"
         Height          =   195
         Left            =   240
         TabIndex        =   195
         Top             =   480
         Width           =   1155
      End
      Begin VB.Label Label52 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Materno"
         Height          =   195
         Left            =   4920
         TabIndex        =   194
         Top             =   480
         Width           =   1185
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nombres"
         Height          =   195
         Left            =   9240
         TabIndex        =   193
         Top             =   480
         Width           =   630
      End
      Begin VB.Label Label54 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   240
         TabIndex        =   192
         Top             =   165
         Width           =   570
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   3480
         TabIndex        =   191
         Top             =   165
         Width           =   1125
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nº"
         Height          =   195
         Left            =   4200
         TabIndex        =   190
         Top             =   1320
         Width           =   180
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo Documento"
         Height          =   255
         Left            =   240
         TabIndex        =   189
         Top             =   900
         Width           =   1335
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Autogenerado"
         Height          =   195
         Left            =   360
         TabIndex        =   188
         Top             =   2280
         Width           =   1005
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Sexo"
         Height          =   195
         Left            =   11430
         TabIndex        =   187
         Top             =   180
         Width           =   360
      End
   End
End
Attribute VB_Name = "frmNuevoTrabajador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Public Codigo As String
Public Descripcion As String
Public scod_fabrica As String
'Dim rstAux As ADODB.Recordset
Dim Strsql As String
Public SAfp As String
Public SSnp As String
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

Public stip_Trabajador As String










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
Load Frm_Cargos_Trabajadores
Frm_Cargos_Trabajadores.TxtFabrica.Text = Txtcod_Fabrica.Text
Frm_Cargos_Trabajadores.txtFabrica_Descripcion.Text = TxtNom_Fabrica.Text
 Frm_Cargos_Trabajadores.Show vbModal
End Sub


Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()
Load frmMantenimientoCategoria

frmMantenimientoCategoria.Show vbModal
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
FillMoneda
FillCategoria
FillCondicion
DTPFechaAfp.Value = ""
frmTipoPension.Visible = False
frmSituacionEps.Visible = False
frmSctrSalud.Visible = False
frmSctrPension.Visible = False
frmRegimenPensionario.Visible = False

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
optNoSctrSalud = True
optNoSCTRPension = True
optNoTrabajadorPensionista = True
optNoAfiliadoEps = True
Option2 = True

txtCodTipoRemuneracion = "1"
txtDesTipoRemuneracion = "fija"
txtCodTipoCuenta = "1"
txtDesTipoCuenta = "Ahorros"
txtCodClaseTrabajador = "01"
txtDesClaseTrabajador = "Trabajador"

Cbo_Moneda.ListIndex = 6
SAfp = "S"
SSnp = "N"

Me.Txt_Adelanto_Quincena = "0"
Me.txtMontoCreVtaSaldo = "0"
Me.txtCodSituacionEps = "11"
Me.txtDesSituacionEps = "ACTIVO O SUBSIDIADO/NO AFILIADO A EPS"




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



















Private Sub Opt_Afp_Click()
Fra_Cuspp.Visible = True
DTPFechaAfp.Visible = True
SAfp = "S"
SSnp = "N"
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
    BuscaCargo (2)
End If
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then

    Call BuscaCosto(1)
   
End If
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
    Call BuscaCargo(1)
 End If
End Sub

Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Txt_Codigo <> "" Then
        BUSCA_Afp (1)
    Else
        BUSCA_Afp (2)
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
End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
End If

End Sub

Private Sub Txt_DesPs_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_DesPs.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(1)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(2)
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
    Txt_Centro.SetFocus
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
            Strsql = "select descripcion from tg_ubigeo  where cod_ubigeo='" & txtCodDistritoDomicilio & "' and substring(cod_ubigeo,5,6)<>'00'"
            txtDesDistritoDomicilio.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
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
            Strsql = "select descripcion from tg_ubigeo  where cod_ubigeo='" & txtCodDistritoMuni & "' and substring(cod_ubigeo,5,6)<>'00'"
            txtDesDistritoMuni.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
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

Private Sub txtDesClaseTrabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        BuscaClaseTrabajador (2)
End If
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BUSCA_Afp (2)
End If
End Sub


Public Sub BUSCA_Afp(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Descripcion as 'Descripción' FROM  Rh_Afp_Personal WHERE Cod_Afp = '" & Trim(Me.Txt_Codigo.Text) & "'"
                    
                    Me.txtDescripcion = Trim(DevuelveCampo(Strsql, cCONNECT))
                    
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
                    If Codigo <> "" Then
                        Me.Txt_Codigo = Trim(Codigo)
                        Me.txtDescripcion = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub


Public Sub BuscaCosto(Tipo As String)


    Dim oTipo As New frmBusqGeneral3
    Dim Rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_CenCost as Codigo, Descripcion as Descripcion from Rh_Centros_Costos where Cod_CenCost like '%" & Trim(Txt_Centro.Text) & "%' order by Cod_CenCost"
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        Txt_Centro.Text = Codigo
        Txt_Descosto.Text = Descripcion
        
        Codigo = "": Descripcion = ""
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        Txt_Tipo.Text = Codigo
        Txt_Documento.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
        Txt_Autogenerado.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
ElseIf Tipo = 2 Then
        Strsql = "Select descripcion from Rh_Tipo_Documentos_Identificacion where Cod_TipoDocIde='" & Txt_Tipo & "'"
        Txt_Documento.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
End If
End Sub


Public Sub Busca_banco(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    Strsql = "Rh_Muestra_Banco '" & Opcion & "','" & Txt_CodBanco & "','" & Txt_Banco & "'"
    
    Txt_CodBanco = ""
    Txt_CodBanco.Tag = ""
    Txt_Banco = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = Strsql
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Banco").Caption = "Codigo"
        .DGridLista.Columns("Cod_Banco").Width = 700
        .DGridLista.Columns("Nom_Banco").Caption = "Banco"
        .DGridLista.Columns("Nom_Banco").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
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
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Banco (" & Opcion & ")"
End Sub


Sub Grabar()
Dim sRows As Integer
On Error GoTo hand
Dim sSexo As String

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



Strsql = "EXEC Rh_Ingresa_Operario '" & Me.Txtcod_Fabrica & "','" & Me.Txt_TipoPs & "','" & txtCodTrabajador.Text & _
"','" & Txt_Centro & "','" & Me.txt_ApTrabajador & " ','" & Me.txt_AmTrabajador & _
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
"," & IIf(IsNull(Me.dtpFechaIngreso.Value), "NULL", "'" & Me.dtpFechaIngreso.Value & "'") & ",'" & vusu & "', '" & txtCodSector & "', '" & txtCodLinea & "','" & txtCodEstablecimiento.Text & "'" '& "'"






Call ExecuteSQL(cCONNECT, Strsql)
'MsgBox IIf(IsNull(DTPFechaAfp.Value), "NULL", "'" & DTPFechaAfp.Value & "'")


If vemp = "03" Then
    

Else
    STIPO = Txt_TipoPs
    SCODTRAB = txtCodTrabajador
    SCODFRABRICA = Txtcod_Fabrica
    Strsql = "SELECT cod_fotocheck FROM TG_Operario where cod_fabrica= '" & SCODFRABRICA & "' and tip_trabajador='" & STIPO & "' and cod_trabajador= '" & SCODTRAB & "'"
    frmCodigoTrab.TXTBARRA.Text = Trim(DevuelveCampo(Strsql, cCONNECT))

    frmCodigoTrab.Show 1
  End If

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "Sistema De Planillas"
End Sub

Private Sub FillMoneda()
Dim rstAux As ADODB.Recordset
    
    Strsql = "select Cod_Moneda,Nom_Moneda as Descripcion from tg_moneda"
             
    Set rstAux = CargarRecordSetDesconectado(Strsql, cCONNECT)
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
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    Strsql = "Rh_Muestra_Banco '" & Opcion & "','" & Txt_CodBanco_cts & "','" & Txt_Banco_cts & "'"
    
    Txt_CodBanco_cts = ""
    Txt_CodBanco_cts.Tag = ""
    Txt_Banco_cts = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = Strsql
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Banco").Caption = "Codigo"
        .DGridLista.Columns("Cod_Banco").Width = 700
        .DGridLista.Columns("Nom_Banco").Caption = "Banco"
        .DGridLista.Columns("Nom_Banco").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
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
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Banco (" & Opcion & ")"
End Sub




Public Sub FillCategoria()
Dim rstAux As ADODB.Recordset
    
    Strsql = "select Codigo_Categoria,Descripcion as Descripcion from Rh_Categoria_Personal"
             
    Set rstAux = CargarRecordSetDesconectado(Strsql, cCONNECT)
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        Txt_Codcargo.Text = Codigo
        Txt_Cargo.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
        Txt_Autogenerado.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub FillCondicion()
Dim rstAux As ADODB.Recordset
    
    Strsql = "select CodTipoTraba,Descripcion as Descripcion from Rh_Condicion_Trabajador"
             
    Set rstAux = CargarRecordSetDesconectado(Strsql, cCONNECT)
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodClaseTrabajador.Text = Codigo
        txtDesClaseTrabajador.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodTipoPension.Text = Codigo
        txtDesTipoPension.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodSituacionEps.Text = Codigo
        txtDesSituacionEps.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodTipoTrabajador.Text = Codigo
        txtDesTipoTrabajador.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodEps.Text = Codigo
        txtDesEps.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodRegPensi.Text = Codigo
        txtDesRegPensi.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodNacionalidad.Text = Codigo
        txtDesNacionalidad.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
        Me.FunctButt1.SetFocus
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodSctrSalud.Text = Codigo
        txtDesSctrSalud.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodSctrPension.Text = Codigo
        txtDesSctrPension.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodTipoCuenta.Text = Codigo
        txtDesTipoCuenta.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodTipoRemuneracion.Text = Codigo
        txtDesTipoRemuneracion.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        oTipo.sQuery = "select Cod_Nivel_Educativo as Codigo, Des_Nivel_Educativo as Descripcion from rh_nivel_educativo where Cod_Nivel_Educativo like '%" & txtCodNivelEducativo & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Nivel_Educativo as Codigo, Des_Nivel_Educativo as Descripcion from rh_nivel_educativo where Des_Nivel_Educativo like '%" & txtDesNivelEducativo & "%' order by descripcion"
    End If
    oTipo.Caption = "Buscar Nivel Educativo"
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
        txtCodNivelEducativo.Text = Codigo
        txtDesNivelEducativo.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodModalidadContrato.Text = Codigo
        txtDesModalidadContrato.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
        Me.txtTeleFijo.SetFocus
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodVia.Text = Codigo
        txtDesVia.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodTipoZona.Text = Codigo
        txtDesTipoZona.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        Me.txtCodEstadoCivil.Text = Codigo
        Me.txtDesEstadoCivil.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        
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
    
    Strsql = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: Strsql = Strsql & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: Strsql = Strsql & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = Strsql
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
                        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
                        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
                    End If
                    If Codigo <> "" Then
                        Me.Txt_TipoPs = Trim(Codigo)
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
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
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
    If Len(Trim(Txt_Centro.Text)) = 0 Then
        MsgBox "No ha ingresado un Centro de Costo para" & vbNewLine & "hacer la busqueda respectiva", vbExclamation, Empty
        Exit Sub
    End If
    
    Dim iRows As Long
    Dim rstAux As ADODB.Recordset
        
    Strsql = "TG_MUESTRA_LINEAS_PRODUCCION_CENTRO_COSTO '" & Txt_Centro.Text & "'"
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = Strsql
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        If Codigo <> "" And rstAux.RecordCount > 0 Then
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
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtCodEstablecimiento.Text = Codigo
        txtEstablecimiento.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        'vCod_costo = DevuelveCampo("select Cod_CenCost from Rh_Centros_Costos where Cod_CenCost ='" & Trim(Txt_centro.Text) & "' order by Cod_CenCost", cCONNECT)
        FunctButt1.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

