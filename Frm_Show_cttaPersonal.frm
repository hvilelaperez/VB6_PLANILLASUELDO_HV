VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_Show_cttaPersonal 
   Appearance      =   0  'Flat
   Caption         =   "Cuenta Corriente Personal"
   ClientHeight    =   8235
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14220
   LinkTopic       =   "Form1"
   ScaleHeight     =   8235
   ScaleWidth      =   14220
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox frmPosicionCtaCte 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   3990
      Left            =   4350
      ScaleHeight     =   3960
      ScaleWidth      =   5475
      TabIndex        =   61
      Top             =   2370
      Visible         =   0   'False
      Width           =   5500
      Begin VB.Frame Frame6 
         Height          =   1095
         Left            =   120
         TabIndex        =   66
         Top             =   300
         Width           =   5235
         Begin VB.TextBox TxtTip_TrabajadorPosic 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1425
            TabIndex        =   70
            Top             =   630
            Width           =   645
         End
         Begin VB.TextBox TxtDes_TrabajadorPosic 
            Height          =   285
            Left            =   2145
            TabIndex        =   69
            Top             =   630
            Width           =   2970
         End
         Begin VB.TextBox TxtCod_FabricaPosic 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1425
            TabIndex        =   68
            Top             =   225
            Width           =   630
         End
         Begin VB.TextBox TxtNom_FabricaPosic 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2145
            TabIndex        =   67
            Top             =   225
            Width           =   2970
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Trabajador:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   150
            TabIndex        =   72
            Top             =   660
            Width           =   1230
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   150
            TabIndex        =   71
            Top             =   255
            Width           =   600
         End
      End
      Begin VB.Frame frmAnoSemanaPosic 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Left            =   165
         TabIndex        =   73
         Top             =   2970
         Width           =   5235
         Begin VB.TextBox TxtSemanaPosic 
            Alignment       =   2  'Center
            Height          =   300
            Left            =   3375
            TabIndex        =   75
            Top             =   225
            Width           =   675
         End
         Begin VB.TextBox TxtAnoPosic 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1425
            TabIndex        =   74
            Top             =   225
            Width           =   690
         End
         Begin VB.Label LblFec_SemanaPosic 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   1425
            TabIndex        =   78
            Top             =   570
            Width           =   3655
         End
         Begin VB.Label lblsemana 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   2520
            TabIndex        =   77
            Top             =   270
            Width           =   690
         End
         Begin VB.Label lblano 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   150
            TabIndex        =   76
            Top             =   270
            Width           =   360
         End
      End
      Begin VB.PictureBox frmMotivoCese2 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   3090
         Left            =   -10
         ScaleHeight     =   3060
         ScaleWidth      =   5460
         TabIndex        =   62
         Top             =   -10
         Width           =   5490
         Begin VB.Frame frmAnoMesPosic 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   885
            Left            =   120
            TabIndex        =   79
            Top             =   1365
            Width           =   5235
            Begin MSComCtl2.DTPicker dtanomesPosic 
               Height          =   315
               Left            =   1425
               TabIndex        =   80
               Top             =   225
               Width           =   2040
               _ExtentX        =   3598
               _ExtentY        =   556
               _Version        =   393216
               CustomFormat    =   "yyyy MMMM"
               Format          =   123863043
               CurrentDate     =   40744
            End
            Begin VB.Label lblanomes 
               AutoSize        =   -1  'True
               Caption         =   "Año - Mes:"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   180
               Left            =   150
               TabIndex        =   81
               Top             =   255
               Width           =   795
            End
         End
         Begin VB.CommandButton CmdImprimirPosic 
            Caption         =   "&Imprimir"
            Height          =   450
            Left            =   3000
            TabIndex        =   64
            Top             =   2460
            Width           =   1140
         End
         Begin VB.CommandButton CmdCerrarPosic 
            Caption         =   "&Cerrar"
            Height          =   450
            Left            =   4215
            TabIndex        =   63
            Top             =   2460
            Width           =   1140
         End
         Begin VB.Line Line2 
            BorderColor     =   &H80000011&
            X1              =   45
            X2              =   5420
            Y1              =   2355
            Y2              =   2355
         End
         Begin VB.Label Label61 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "IMPRIMIR POSICION CTA. CTE."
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
            Left            =   75
            TabIndex        =   65
            Top             =   45
            Width           =   5340
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            X1              =   0
            X2              =   6195
            Y1              =   270
            Y2              =   270
         End
      End
   End
   Begin VB.Frame Frame4 
      Height          =   735
      Left            =   0
      TabIndex        =   36
      Top             =   7455
      Visible         =   0   'False
      Width           =   8055
      Begin VB.TextBox txtsaldo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   6720
         TabIndex        =   43
         Top             =   240
         Width           =   1065
      End
      Begin VB.TextBox txtctacte 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   1200
         TabIndex        =   38
         Top             =   240
         Width           =   1065
      End
      Begin VB.TextBox txttienda 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   3600
         TabIndex        =   37
         Top             =   240
         Width           =   1065
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Importe PreLiquidación:"
         Height          =   195
         Left            =   4920
         TabIndex        =   41
         Top             =   270
         Width           =   1665
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Saldo CtaCte:"
         Height          =   195
         Left            =   120
         TabIndex        =   40
         Top             =   270
         Width           =   975
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Venta Tienda:"
         Height          =   195
         Left            =   2520
         TabIndex        =   39
         Top             =   270
         Width           =   1005
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   6045
      Left            =   12480
      TabIndex        =   9
      Top             =   1320
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   10663
      Custom          =   $"Frm_Show_cttaPersonal.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1600
      ControlHeigth   =   490
      ControlSeparator=   60
   End
   Begin VB.Frame Frame2 
      Height          =   6060
      Left            =   0
      TabIndex        =   8
      Top             =   1320
      Width           =   12375
      Begin VB.Frame Frame5 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1545
         Left            =   2310
         TabIndex        =   44
         Top             =   1560
         Visible         =   0   'False
         Width           =   8175
         Begin VB.Frame fraSemanal 
            Height          =   492
            Left            =   100
            TabIndex        =   45
            Top             =   120
            Width           =   7812
            Begin VB.TextBox Text2 
               Height          =   300
               Left            =   3120
               TabIndex        =   47
               Top             =   140
               Width           =   492
            End
            Begin VB.TextBox Text1 
               Height          =   285
               Left            =   1340
               TabIndex        =   46
               Top             =   140
               Width           =   690
            End
            Begin VB.Label lblFecha 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               ForeColor       =   &H80000008&
               Height          =   240
               Left            =   3840
               TabIndex        =   50
               Top             =   180
               Width           =   3228
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "Semana :"
               Height          =   192
               Left            =   2280
               TabIndex        =   49
               Top             =   170
               Width           =   672
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               Caption         =   "Año:"
               Height          =   192
               Left            =   120
               TabIndex        =   48
               Top             =   168
               Width           =   336
            End
         End
         Begin FunctionsButtons.FunctButt FunctButt5 
            Height          =   510
            Left            =   2880
            TabIndex        =   51
            Top             =   720
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Show_cttaPersonal.frx":044E
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin VB.Frame Fra_Pase 
         Height          =   1935
         Left            =   4200
         TabIndex        =   20
         Top             =   1920
         Visible         =   0   'False
         Width           =   4215
         Begin VB.Frame Fra_Anomes 
            Height          =   855
            Left            =   120
            TabIndex        =   29
            Top             =   240
            Width           =   3855
            Begin MSComCtl2.DTPicker DTPicker1 
               Height          =   300
               Left            =   1440
               TabIndex        =   30
               Top             =   360
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   529
               _Version        =   393216
               CustomFormat    =   "MMM yyyy"
               Format          =   123863043
               CurrentDate     =   38762
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Año-Mes"
               Height          =   195
               Left            =   360
               TabIndex        =   31
               Top             =   360
               Width           =   630
            End
         End
         Begin VB.Frame fraSemana 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   120
            TabIndex        =   24
            Top             =   240
            Width           =   3885
            Begin VB.TextBox txtAnhioSem 
               Height          =   285
               Left            =   765
               TabIndex        =   26
               Top             =   240
               Width           =   690
            End
            Begin VB.TextBox txtSemana 
               Height          =   300
               Left            =   2640
               TabIndex        =   25
               Top             =   225
               Width           =   750
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "Año:"
               Height          =   195
               Left            =   285
               TabIndex        =   28
               Top             =   285
               Width           =   330
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Semana :"
               Height          =   195
               Left            =   1845
               TabIndex        =   27
               Top             =   285
               Width           =   675
            End
         End
         Begin FunctionsButtons.FunctButt FunctButt4 
            Height          =   510
            Left            =   840
            TabIndex        =   21
            Top             =   1320
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Show_cttaPersonal.frx":04E4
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
         Height          =   5850
         Left            =   90
         TabIndex        =   10
         Top             =   120
         Width           =   12135
         _ExtentX        =   21405
         _ExtentY        =   10319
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
         Column(1)       =   "Frm_Show_cttaPersonal.frx":057A
         Column(2)       =   "Frm_Show_cttaPersonal.frx":0642
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Show_cttaPersonal.frx":06E6
         FormatStyle(2)  =   "Frm_Show_cttaPersonal.frx":081E
         FormatStyle(3)  =   "Frm_Show_cttaPersonal.frx":08CE
         FormatStyle(4)  =   "Frm_Show_cttaPersonal.frx":0982
         FormatStyle(5)  =   "Frm_Show_cttaPersonal.frx":0A5A
         FormatStyle(6)  =   "Frm_Show_cttaPersonal.frx":0B12
         ImageCount      =   0
         PrinterProperties=   "Frm_Show_cttaPersonal.frx":0BF2
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   14175
      Begin VB.Frame frmoti 
         Height          =   975
         Left            =   4770
         TabIndex        =   53
         Top             =   210
         Visible         =   0   'False
         Width           =   5895
         Begin VB.ComboBox Combo1 
            Height          =   315
            Left            =   4080
            TabIndex        =   59
            Top             =   600
            Width           =   1695
         End
         Begin VB.TextBox Text4 
            Height          =   285
            Left            =   960
            MaxLength       =   3
            TabIndex        =   57
            Top             =   255
            Width           =   705
         End
         Begin VB.TextBox Text3 
            Height          =   285
            Left            =   1680
            TabIndex        =   56
            Top             =   255
            Width           =   3705
         End
         Begin VB.ComboBox Cbo_Motivo_Prestamo 
            Height          =   315
            Left            =   1440
            TabIndex        =   54
            Top             =   600
            Width           =   1935
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Estado"
            Height          =   195
            Left            =   3480
            TabIndex        =   60
            Top             =   600
            Width           =   495
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   120
            TabIndex        =   58
            Top             =   240
            Width           =   570
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Motivo Prestamo :"
            Height          =   195
            Left            =   120
            TabIndex        =   55
            Top             =   600
            Width           =   1395
         End
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Motivo Prestamo"
         Height          =   375
         Left            =   240
         TabIndex        =   52
         Top             =   720
         Width           =   1335
      End
      Begin VB.Frame Frame3 
         Height          =   975
         Left            =   7560
         TabIndex        =   32
         Top             =   120
         Visible         =   0   'False
         Width           =   3495
         Begin VB.TextBox txtimporte 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   285
            Left            =   1920
            TabIndex        =   42
            Top             =   240
            Width           =   1425
         End
         Begin VB.TextBox txtfeccalculo 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   285
            Left            =   1920
            TabIndex        =   33
            Top             =   555
            Width           =   1425
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Cálculo:"
            Height          =   195
            Left            =   120
            TabIndex        =   35
            Top             =   540
            Width           =   1065
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Importe Liq. (Sin cta.cte.)"
            Height          =   195
            Left            =   120
            TabIndex        =   34
            Top             =   225
            Width           =   1770
         End
      End
      Begin VB.OptionButton Opt_Estado 
         Caption         =   "Estado"
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   480
         Width           =   1215
      End
      Begin VB.OptionButton Opt_Trabajador 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   11280
         TabIndex        =   7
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
      Begin VB.Frame Fra_TipoTrabajador 
         Height          =   975
         Left            =   1680
         TabIndex        =   13
         Top             =   120
         Width           =   5775
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   1680
            TabIndex        =   2
            Top             =   240
            Width           =   3705
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   960
            MaxLength       =   3
            TabIndex        =   0
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2280
            TabIndex        =   5
            Top             =   555
            Width           =   3105
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1440
            MaxLength       =   4
            TabIndex        =   4
            Top             =   555
            Width           =   780
         End
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   960
            MaxLength       =   1
            TabIndex        =   3
            Top             =   555
            Width           =   420
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   120
            TabIndex        =   15
            Top             =   225
            Width           =   570
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   540
            Width           =   810
         End
      End
      Begin VB.Frame Fra_Estado 
         Height          =   975
         Left            =   1680
         TabIndex        =   16
         Top             =   120
         Visible         =   0   'False
         Width           =   5775
         Begin VB.TextBox Txt_Cod_Fabrica 
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   1
            Top             =   255
            Width           =   705
         End
         Begin VB.TextBox Txt_Nomfabrica 
            Height          =   285
            Left            =   1920
            TabIndex        =   22
            Top             =   255
            Width           =   3705
         End
         Begin VB.ComboBox Cbo_Estado 
            Height          =   315
            Left            =   1200
            TabIndex        =   18
            Top             =   600
            Width           =   2295
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   360
            TabIndex        =   23
            Top             =   240
            Width           =   570
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Estado"
            Height          =   195
            Left            =   360
            TabIndex        =   17
            Top             =   600
            Width           =   495
         End
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   630
      Left            =   8160
      TabIndex        =   19
      Top             =   7515
      Width           =   5985
      _ExtentX        =   10557
      _ExtentY        =   1111
      Custom          =   $"Frm_Show_cttaPersonal.frx":0DCA
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   600
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   11760
      Top             =   6000
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Show_cttaPersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public TipoAdd2 As String
Public TipoAdd3 As String
Public Opcion As String
Dim rs As New ADODB.Recordset
Dim rposi As Boolean
Dim clave As String
Dim StrSQL As String

Private Sub Cbo_Estado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabrica 1
    FunctButt2.SetFocus
End If
End Sub

Private Sub CmdCerrarPosic_Click()
    frmPosicionCtaCte.Visible = False
End Sub

Private Sub CmdImprimirPosic_Click()
    Call ImprimirPosic
End Sub

Private Sub ImprimirPosic()
    Dim EsOpen  As Integer
    
    If Trim(Me.TxtCod_FabricaPosic.Text) = "" Then
                MsgBox "Seleccione la Fabrica", vbInformation, Me.Caption
                Me.TxtCod_FabricaPosic.SetFocus
                Exit Sub
    End If
    
    If UCase(Trim(TxtTip_TrabajadorPosic.Text)) = "O" Then
        If Trim(Me.TxtAnoPosic.Text) = "" Then
            MsgBox "Seleccione el año", vbInformation, Me.Caption
            Me.TxtAnoPosic.SetFocus
            Exit Sub
        End If
        If Trim(Me.TxtSemanaPosic.Text) = "" Then
            MsgBox "Seleccione la Semana", vbInformation, Me.Caption
            Me.TxtSemanaPosic.SetFocus
            Exit Sub
        End If
    End If
    
    ReportePosic

End Sub
Sub ReportePosic()
On Error GoTo ErrorImpresion
Dim StrSQL As String
Dim varCod_Fabrica As String
Dim sAno  As String
Dim sMes  As String

    Dim oo As Object
    
    varCod_Fabrica = TxtCod_FabricaPosic.Text
    
    StrSQL = "select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp & "'"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPosicionCtaCte.xlt"
    oo.Visible = True
    
    sAno = "": sMes = ""
    If UCase(Trim(TxtTip_TrabajadorPosic.Text)) = "O" Then
        sAno = TxtAnoPosic.Text
        sMes = TxtSemanaPosic.Text
    Else
        sAno = Format(dtanomesPosic, "yyyy")
        sMes = Format(dtanomesPosic, "mm")
    End If
    
    sMes = Format(sMes, "00")
    
    oo.Run "REPORTE", varCod_Fabrica, TxtTip_TrabajadorPosic.Text, sAno, sMes, cCONNECT, DevuelveCampo(StrSQL, cCONNECT), vusu
            
    Screen.MousePointer = vbNormal
    oo.Visible = True
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
Private Sub Form_Load()

Dim sSeguridad As String
Dim sSeguridad1 As String

sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad

sSeguridad1 = get_botones1(Me, vper, vemp, Me.Name)
FunctButt3.FunctionsUser = sSeguridad

Fill_Prestamo
Fillstatus
Fillstatus2
Opcion = "1"
DTPicker1.Value = Date
Frame3.Visible = False
Frame4.Visible = False

frmAnoSemanaPosic.Top = frmAnoMesPosic.Top
frmAnoSemanaPosic.Left = frmAnoMesPosic.Left
frmAnoSemanaPosic.Width = frmAnoMesPosic.Width
frmAnoSemanaPosic.Height = frmAnoMesPosic.Height

frmPosicionCtaCte.Top = 2370
frmPosicionCtaCte.Left = 4395
frmPosicionCtaCte.Width = 5500
frmPosicionCtaCte.Height = 3105
End Sub

Private Sub Fill_Prestamo()
Dim rstAux As ADODB.Recordset
    
    StrSQL = "select Cod_Motivo,Descripcion from Rh_Motivo_Prestamo"
             
    Set rstAux = CargarRecordSetDesconectado(StrSQL, cCONNECT)
    Cbo_Motivo_Prestamo.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Motivo_Prestamo.AddItem !Cod_Motivo & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Motivo_Prestamo.ListCount > 0 Then Cbo_Motivo_Prestamo.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim StrSQL As String
    Select Case ActionName
            Case "ADICIONAR"
                
                frm_Ing_Prestamo.TxtTip_Trabajador = TxtTip_Trabajador
                frm_Ing_Prestamo.TxtCod_Trabajador = TxtCod_Trabajador
                frm_Ing_Prestamo.TxtNom_Trabajador = TxtNom_Trabajador
                frm_Ing_Prestamo.Txtcod_Fabrica = Txtcod_Fabrica
                frm_Ing_Prestamo.TxtNom_Fabrica = TxtNom_Fabrica
                frm_Ing_Prestamo.Saccion = "I"
                frm_Ing_Prestamo.Mostrar_Info_LinCre
                frm_Ing_Prestamo.Show 1
                Opt_Trabajador_Click
                TxtTip_Trabajador = SxTxtTip_Trabajador
                TxtCod_Trabajador = SxTxtCod_Trabajador
                TxtNom_Trabajador = SxTxtNom_Trabajador
                frm_Ing_Prestamo.Txtcod_Fabrica = Txtcod_Fabrica
                
                Set frm_Ing_Prestamo = Nothing
                
                mostrar
                GridEX1.MoveLast
                
                Call FunctButt1_ActionClick(1, 0, "DETALLE")
            
            Case "MODIFICAR"
                If GridEX1.RowCount = 0 Then Exit Sub
                frm_Ing_Prestamo.Saccion = "U"
                frm_Ing_Prestamo.TxtTip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
                frm_Ing_Prestamo.TxtCod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
                frm_Ing_Prestamo.TxtNom_Trabajador = GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                frm_Ing_Prestamo.Sec = GridEX1.Value(GridEX1.Columns("Sec").Index)
                frm_Ing_Prestamo.Txt_Monto = GridEX1.Value(GridEX1.Columns("Monto_Prestamo").Index)
                frm_Ing_Prestamo.Txt_cuotas = GridEX1.Value(GridEX1.Columns("Nro_Cuotas").Index)
                frm_Ing_Prestamo.Txt_obs = GridEX1.Value(GridEX1.Columns("Observaciones").Index)
                frm_Ing_Prestamo.txtTipDocu = GridEX1.Value(GridEX1.Columns("TIPO").Index)
                frm_Ing_Prestamo.txtSerie = GridEX1.Value(GridEX1.Columns("SERIE").Index)
                frm_Ing_Prestamo.txtNumero = GridEX1.Value(GridEX1.Columns("NUMERO").Index)
                
                frm_Ing_Prestamo.txtTipDocu.Enabled = False
                frm_Ing_Prestamo.txtSerie.Enabled = False
                frm_Ing_Prestamo.txtNumero.Enabled = False
                
                BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Motivo_Aplicacion").Index), 1, frm_Ing_Prestamo.cbo_TipoAplicacion
                BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Motivo").Index), 1, frm_Ing_Prestamo.Cbo_Motivo_Prestamo
                BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Clase_planilla").Index), 1, frm_Ing_Prestamo.Cbo_Clase
                If (Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) = "O" Or Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) = "o") And Right(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index), 4) = "001" Then
                    frm_Ing_Prestamo.fraSemana.Visible = True
                    frm_Ing_Prestamo.Fra_Periodo_Mensual.Visible = False
                    frm_Ing_Prestamo.txtAnhioSem.Text = Left(GridEX1.Value(GridEX1.Columns("Ano_Mes_Inicio_Pago").Index), 4)
                    frm_Ing_Prestamo.txtSemana.Text = Right(GridEX1.Value(GridEX1.Columns("Ano_Mes_Inicio_Pago").Index), 2)
                    StrSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Left(GridEX1.Value(GridEX1.Columns("Ano_Mes_Inicio_Pago").Index), 4) & "' AND SEMANA = '" & Right(GridEX1.Value(GridEX1.Columns("Ano_Mes_Inicio_Pago").Index), 2) & "' order by Fec_Inicio"
                    frm_Ing_Prestamo.lblFecha.Caption = Trim(DevuelveCampo(StrSQL, cCONNECT))
             '       frm_Ing_Prestamo.fraSemana.Enabled = False
                Else
                    frm_Ing_Prestamo.fraSemana.Visible = False
                    frm_Ing_Prestamo.Fra_Periodo_Mensual.Visible = True
                    frm_Ing_Prestamo.Fra_Periodo_Mensual.Enabled = True
                    frm_Ing_Prestamo.DTPicker1.Enabled = True
                    frm_Ing_Prestamo.DTPicker1 = "01" + "/" + Right(GridEX1.Value(GridEX1.Columns("Ano_Mes_Inicio_Pago").Index), 2) + "/" + Left(GridEX1.Value(GridEX1.Columns("Ano_Mes_Inicio_Pago").Index), 4)
                    
                End If
                frm_Ing_Prestamo.TxtTip_Trabajador.Enabled = False
                frm_Ing_Prestamo.TxtCod_Trabajador.Enabled = False
                frm_Ing_Prestamo.TxtNom_Trabajador.Enabled = False
                'frm_Ing_Prestamo.cbo_TipoAplicacion.Enabled = False
                
                frm_Ing_Prestamo.Txtcod_Fabrica.Enabled = False
                frm_Ing_Prestamo.TxtNom_Fabrica.Enabled = False
                
                frm_Ing_Prestamo.Txtcod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
                frm_Ing_Prestamo.TxtNom_Fabrica = DevuelveCampo("Select Nom_fabrica from tg_empresa where cod_fabrica='" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "'", cCONNECT)
                
                If GridEX1.Value(GridEX1.Columns("flg_Status").Index) <> "P" Then
                    frm_Ing_Prestamo.Cbo_Motivo_Prestamo.Enabled = False
                    frm_Ing_Prestamo.Txt_cuotas.Enabled = False
                    frm_Ing_Prestamo.Txt_Monto.Enabled = False
                    frm_Ing_Prestamo.DTPicker1.Enabled = False
                    frm_Ing_Prestamo.cbo_TipoAplicacion.Enabled = False
                End If
                    frm_Ing_Prestamo.DTPano.Visible = False
                frm_Ing_Prestamo.Label12.Visible = False
                'frm_Ing_Prestamo.Cbo_Motivo_Prestamo.Enabled = False
                'frm_Ing_Prestamo.cbo_TipoAplicacion.Enabled = False
                
                clave = GridEX1.Value(GridEX1.Columns("Sec").Index)
                frm_Ing_Prestamo.Mostrar_Info_LinCre
                frm_Ing_Prestamo.Show 1
                mostrar
                rposi = GridEX1.Find(GridEX1.Columns("Sec").Index, jgexGreaterThanOrEqualTo, clave)
             
            Case "ELIMINAR"
                If GridEX1.RowCount = 0 Then Exit Sub
                Eliminar
                mostrar
            
            Case "DETALLE"
                If GridEX1.RowCount = 0 Then Exit Sub
                Frm_Detalle_Prestamo.stipo_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
                Frm_Detalle_Prestamo.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
                Frm_Detalle_Prestamo.scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
                
                Frm_Detalle_Prestamo.sSec = GridEX1.Value(GridEX1.Columns("Sec").Index)
                Frm_Detalle_Prestamo.Snombres = GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                Frm_Detalle_Prestamo.mostrar
                Frm_Detalle_Prestamo.Caption = "Trabajador : " & GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                Frm_Detalle_Prestamo.Show 1
            
            Case "CAMBIO"
                If GridEX1.RowCount = 0 Then Exit Sub
                Grabar
                mostrar
            
            Case "HISCTACTE"
                If GridEX1.RowCount = 0 Then Exit Sub
                    ReporteHis
            
            Case "APLICACION"
                    Frame5.Visible = True
                    Text1.SetFocus
                    Text1.Text = ""
                    lblFecha = ""
                    Text2.Text = ""
                    
            Case "PRENDAS"
                If GridEX1.RowCount = 0 Then Exit Sub
                Frm_Detalle_Prendas.stipo_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
                Frm_Detalle_Prendas.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
                Frm_Detalle_Prendas.scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
                
                Frm_Detalle_Prendas.sSec = GridEX1.Value(GridEX1.Columns("Sec").Index)
                Frm_Detalle_Prendas.Snombres = GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                Frm_Detalle_Prendas.mostrar
                Frm_Detalle_Prendas.Caption = "Trabajador : " & GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                Frm_Detalle_Prendas.Show 1
                    
            Case "DIFERIRPRE"
                If GridEX1.RowCount = 0 Then Exit Sub
                FrmDiferirPrestamos.stipo_trabajador = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
                FrmDiferirPrestamos.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
                FrmDiferirPrestamos.scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
                FrmDiferirPrestamos.sSec = GridEX1.Value(GridEX1.Columns("Sec").Index)
                FrmDiferirPrestamos.Snombres = GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                If (Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) = "O" Or Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) = "o") And Right(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index), 4) = "001" Then
                    FrmDiferirPrestamos.fraSemana.Visible = True
                    FrmDiferirPrestamos.Fra_Periodo_Mensual.Visible = False
                    FrmDiferirPrestamos.txtAnhioSem.Text = Year(Date)
            '        FrmDiferirPrestamos.txtSemana.SetFocus
            '        Strsql = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Left(GridEX1.Value(GridEX1.Columns("Ano_Mes_Inicio_Pago").Index), 4) & "' AND SEMANA = '" & Right(GridEX1.Value(GridEX1.Columns("Ano_Mes_Inicio_Pago").Index), 2) & "' order by Fec_Inicio"
            '        FrmDiferirPrestamos.lblFecha.Caption = Trim(DevuelveCampo(Strsql, cCONNECT))
             
                Else
                    FrmDiferirPrestamos.fraSemana.Visible = False
                    FrmDiferirPrestamos.Fra_Periodo_Mensual.Visible = True
                    FrmDiferirPrestamos.Fra_Periodo_Mensual.Enabled = True
                    FrmDiferirPrestamos.DTPicker1.Enabled = True
                    FrmDiferirPrestamos.DTPicker1 = Date
                    
                End If
                FrmDiferirPrestamos.Caption = "Trabajador : " & GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index)
                FrmDiferirPrestamos.Show 1
                
            Case "POSICION_CTACTE"
                TxtCod_FabricaPosic.Text = "": TxtNom_FabricaPosic.Text = ""
                TxtTip_TrabajadorPosic.Text = "": TxtDes_TrabajadorPosic.Text = ""
                
                frmPosicionCtaCte.Visible = True
                frmAnoMesPosic.Visible = False
                frmAnoSemanaPosic.Visible = False
                
                TxtCod_FabricaPosic.Enabled = True
                TxtCod_FabricaPosic.SetFocus
            
            Case "TRASLADO_SALDOS"
                TrasladarSaldos
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            If Opt_Trabajador.Value Then
                Frame3.Visible = True
                Frame4.Visible = True
                Frame3.Enabled = False
                Frame4.Enabled = False
            Else
                Frame3.Visible = False
                Frame4.Visible = False
            End If
        
            mostrar
            mostrar1
    End Select
End Sub

Sub ReporteAplicacion()
Dim sempresas As String
Dim rs As New ADODB.Recordset
Dim oo As Object
Dim StrSQL As String

On Error GoTo ErrorImpresion

    StrSQL = "SELECT Des_Empresa FROM seg_empresas WHERE Cod_Empresa = '" & vemp & "'"
   sempresas = Trim(DevuelveCampo(StrSQL, cSEGURIDAD))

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
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub ReporteHis()
Dim rs As New ADODB.Recordset
Dim oo As Object
Dim sEmpresa As String
On Error GoTo ErrorImpresion

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptHistoricoCuentaCorriente.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index), Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1), Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4), GridEX1.Value(GridEX1.Columns("Apellidos_Nombres").Index), cCONNECT, sEmpresa
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "PLANILLA"
    Frm_Asignar_PlanillaPago.Show 1
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Reporte
Case "PRELIQUIDA"
    If Trim(Txtcod_Fabrica.Text) = "" Then
        MsgBox "Debe Elegir la Fabrica", vbInformation, "Mensaje del Sistema"
        Opt_Trabajador.Value = True
        
        Me.Txtcod_Fabrica.SetFocus
        Exit Sub
    End If
    If Trim(TxtTip_Trabajador) = "" Then
        MsgBox "Debe Elegir el Tipo de Trabajador", vbInformation, "Mensaje del Sistema"
        Opt_Trabajador.Value = True
        
        Me.TxtTip_Trabajador.SetFocus
        Exit Sub
    End If
    ReportePreLiqui
Case "VALE"

        If GridEX1.RowCount = 0 Then Exit Sub
        
        With frmExcelCal
            .Show 1
            EsOpen = .Opcion
        End With
    
        If EsOpen = 0 Then
            VALE
        Else
           VALEopen
        End If
Case "IMPVALMAS"

    With Frm_Show_cttaPersonal_ValMasivo
        .Show 1
    End With
        
Case "SALIR"
    Unload Me
End Select

End Sub
Sub VALEopen()
On Error GoTo ErrorImpresion

    Dim rsVale As ADODB.Recordset
    Dim oo As Object
    Dim oConexOo As String
    Dim UsuOo As String
    Dim PswOo As String
    Dim StrSQL As String
    Dim sRutaLogo As String
    Dim EsOpen As String
    Dim vOpcionSP As String
    Dim Ruta As String


            StrSQL = "SELECT ConexRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
            oConexOo = DevuelveCampo(StrSQL, cSEGURIDAD)
            
            StrSQL = "SELECT UsuRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
            UsuOo = DevuelveCampo(StrSQL, cSEGURIDAD)
            
            StrSQL = "SELECT PswRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
            PswOo = DevuelveCampo(StrSQL, cSEGURIDAD)
            Ruta = vRuta & "\VoucherPrestamo.ots"
            
            Set oo = CreateObject("ooBusiness.Calc")
            
            oo.OfficeTemplateSheet = Ruta
            oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
            oo.MacroLibraryName = "Library1"
            oo.MacroModuleName = "Module1"
            oo.MacroName = "Reporte"
            
            StrSQL = "Rh_Sm_Muestra_Voucher_Personal '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & GridEX1.Value(GridEX1.Columns("Sec").Index) & "'"
 
            Set rsVale = CargarRecordSetDesconectado(StrSQL, cCONNECT)
   
            Dim letras As String
            Dim fabrica As String
            Dim Tipo As String
            Dim Codigo As String
            Dim Sec As String
            
            fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
            Tipo = Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1)
            Codigo = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
            Sec = GridEX1.Value(GridEX1.Columns("Sec").Index)
            
            letras = letra(rsVale!Monto_Prestamo)
            sRutaLogo = ""

            oo.Run fabrica, Tipo, Codigo, Sec, letras, oConexOo, sRutaLogo, UsuOo, PswOo
            
                
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Sub VALE()

On Error GoTo ErrorImpresion
Dim rsVale As ADODB.Recordset
Dim oo As Object
Dim estado As String
Dim sRuta_Logo As String
    
    sRuta_Logo = DevuelveCampo("SELECT RUTA_LOGO = ISNULL(RUTA_LOGO,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\VoucherPrestamo.XLT"
  
    
    StrSQL = "Rh_Sm_Muestra_Voucher_Personal '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & GridEX1.Value(GridEX1.Columns("Sec").Index) & "'"
             
    Set rsVale = CargarRecordSetDesconectado(StrSQL, cCONNECT)
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", rsVale, letra(rsVale!Monto_Prestamo)
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
    
End Sub


Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Fra_Pase.Visible = False
    Frm_TransferenciaPlanilla.ano = Year(DTPicker1)
    Frm_TransferenciaPlanilla.mes = Format(Month(DTPicker1), "00")
    Frm_TransferenciaPlanilla.mostrar
    If Frm_TransferenciaPlanilla.GridEX1.RowCount = 0 Then Exit Sub
    Fra_Pase.Visible = False
    Frm_TransferenciaPlanilla.Show 1
    
Case "CANCELAR"
    Fra_Pase.Visible = False
End Select
End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
     ReporteAplicacion
    
Case "CANCELAR"
    Frame5.Visible = False
End Select
End Sub

Private Sub Opt_Estado_Click()
    Frame3.Visible = False
    Frame4.Visible = False
    Fra_TipoTrabajador.Visible = False
    Fra_Estado.Visible = True
    frmoti.Visible = False
    TxtNom_Trabajador = ""
    TxtCod_Trabajador = ""
    Text4.Text = ""
'    Txt_Cod_Fabrica.Text = ""
'    Txt_Nomfabrica.Text = ""
'    Txtcod_Fabrica.Text = ""
'    TxtNom_Fabrica.Text = ""
'    Text3.Text = ""
    Txt_Cod_Fabrica.SetFocus
    Opcion = "2"
End Sub

Private Sub Opt_Trabajador_Click()
    Frame3.Visible = False
    Frame4.Visible = False
    Fra_TipoTrabajador.Visible = True
    Fra_Estado.Visible = False
    frmoti.Visible = False
    Opcion = "1"
    'TxtNom_Trabajador = ""
'    Txt_Nomfabrica.Text = ""
'    'TxtCod_Trabajador = ""
'    Text4.Text = ""
'    Txt_Cod_Fabrica.Text = ""
'    TxtNom_Fabrica.Text = ""
'    Text3.Text = ""
'    Txtcod_Fabrica.Text = ""
If Txt_Cod_Fabrica.Enabled = False Then
    Txtcod_Fabrica.SetFocus
 End If
End Sub

Private Sub Option1_Click()
    Frame3.Visible = False
    Frame4.Visible = False
    Fra_TipoTrabajador.Visible = False
    Fra_Estado.Visible = False
    frmoti.Visible = True
    TxtNom_Trabajador = ""
    TxtCod_Trabajador = ""
'    Text4.Text = ""
'    TxtNom_Fabrica.Text = ""
'    Txt_Nomfabrica.Text = ""
'    Text3.Text = ""
'    Txt_Cod_Fabrica.Text = ""
'    Txtcod_Fabrica.Text = ""
    Cbo_Motivo_Prestamo.Visible = True
    Opcion = "3"
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    Text2.SetFocus
End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.Text2.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
    Else
        Call SoloNumeros(Me.Text2, KeyAscii, False, 0, 2)
    End If
End Sub


Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim StrSQL As String
    Select Case Tipo
        Case 1:
                    StrSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.Text1.Text & "' AND SEMANA = '" & Me.Text2.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(StrSQL, cCONNECT))
                    Me.FunctButt5.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me

                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.Text1.Text & "' order by Fec_Inicio"
                    End If

                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Text2.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        Me.FunctButt1.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
        Case 4

    End Select
   'AVANZA 13
End Sub

Public Sub BUSCA_SEMANAPOSIC(Tipo As Integer)
Dim StrSQL As String
    Select Case Tipo
        Case 1:
                    StrSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.TxtAnoPosic.Text & "' AND SEMANA = '" & Me.TxtSemanaPosic.Text & "' order by Fec_Inicio"
                    Me.LblFec_SemanaPosic.Caption = Trim(DevuelveCampo(StrSQL, cCONNECT))
                    Me.CmdImprimirPosic.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me

                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.TxtAnoPosic.Text & "' order by Fec_Inicio"
                    End If

                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.TxtSemanaPosic.Text = Trim(Codigo)
                        Me.LblFec_SemanaPosic.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        Me.CmdImprimirPosic.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
        Case 4

    End Select
   'AVANZA 13
End Sub
Private Sub Text4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabrica_f 1
End If

End Sub

Private Sub Txt_Cod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabricaEmpresa 1
    Cbo_Estado.SetFocus
End If
End Sub


Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.txtAnhioSem.Text) <> "" Then Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub TxtAnoPosic_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.TxtAnoPosic.Text) <> "" Then Me.TxtSemanaPosic.SetFocus
    Else
        Call SoloNumeros(Me.TxtAnoPosic, KeyAscii, False, 0, 4)
    End If
End Sub


Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabrica 1
    TxtTip_Trabajador.SetFocus
End If


End Sub

Private Sub TxtCod_FabricaPosic_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabricaPosic 1
    TxtTip_TrabajadorPosic.SetFocus
End If
End Sub


Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    FunctButt2.SetFocus
End If

End Sub


Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre,Estado=case when Fec_Cese is null then 'Activo' else 'Cesado' end,(LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre2 from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre,Estado=case when Fec_Cese is null then 'Activo' else 'Cesado' end,(LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre2 from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_fabrica='" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre,Estado=case when Fec_Cese is null then 'Activo' else 'Cesado' end,(LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre2 from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' and tip_trabajador='" & TxtTip_Trabajador & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000
oTipo.gexLista.Columns("Estado").Width = 1000
oTipo.gexLista.Columns("nombre2").Width = 0

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
    TipoAdd3 = TipoAdd
End If

If Trim(Codigo) <> "" Then
    TipoAdd = TipoAdd3
    
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = "": TipoAdd3 = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
    FunctButt2.SetFocus
End If

End Sub

Private Sub Fillstatus()
Dim rstAux As ADODB.Recordset
    
    StrSQL = "select flg_Status,Descripcion from Rh_Status_Prestamos"
             
    Set rstAux = CargarRecordSetDesconectado(StrSQL, cCONNECT)
    Cbo_Estado.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Estado.AddItem !flg_Status & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Estado.ListCount > 0 Then Cbo_Estado.ListIndex = 1
    Set rstAux = Nothing
End Sub

Private Sub Fillstatus2()
Dim rstAux As ADODB.Recordset
    
    StrSQL = "select flg_Status,Descripcion from Rh_Status_Prestamos"
             
    Set rstAux = CargarRecordSetDesconectado(StrSQL, cCONNECT)
    Combo1.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Combo1.AddItem !flg_Status & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Combo1.ListCount > 0 Then Combo1.ListIndex = 1
    Set rstAux = Nothing
End Sub

Sub mostrar1()
Set rs = Nothing
rs.CursorLocation = adUseClient

If Opt_Estado Then
    scod_fabrica = Txt_Cod_Fabrica
End If

If Opt_Trabajador Then
    scod_fabrica = Txtcod_Fabrica
End If

StrSQL = "RH_ENCUENTRA_IMPORTE_PRE_LIQUIDACION_CTACTE_TIENDA '" & scod_fabrica & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "'"
rs.Open StrSQL, cCONNECT

If rs.RecordCount Then
    
    For i = 1 To rs.RecordCount


    If IsNull(rs!IMPORTE_PRELIQUIDACION) Then
        txtimporte.Text = ""
    Else
        txtimporte.Text = rs!IMPORTE_PRELIQUIDACION
    End If
    
    If IsNull(rs!fec_ultcalculo_disponible) Then
        txtfeccalculo.Text = ""
    Else
        txtfeccalculo.Text = rs!fec_ultcalculo_disponible
    End If
    
    If IsNull(rs!SALDO_CTACTE) Then
        txtctacte.Text = ""
    Else
        txtctacte.Text = rs!SALDO_CTACTE
    End If
    
    If IsNull(rs!Ventas_Tienda) Then
        txttienda.Text = ""
    Else
        txttienda.Text = rs!Ventas_Tienda
    End If
    
    If IsNull(rs!disponible) Then
        txtsaldo.Text = ""
    Else
        txtsaldo.Text = rs!disponible
    End If

        rs.MoveNext
    Next
End If

End Sub

Sub mostrar()
Dim StrSQL As String
On Error GoTo Fin
Dim scod_fabrica As String

If Opt_Estado Then
    scod_fabrica = Txt_Cod_Fabrica
End If

If Opt_Trabajador Then
    scod_fabrica = Txtcod_Fabrica
End If

If Option1 Then
    scod_fabrica = Text4
End If

StrSQL = "Rh_Sm_Muestra_Ctta_Personal '" & Opcion & "','" & scod_fabrica & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & Left(Cbo_Estado, 2) & "','" & vusu & "', '" & Left(Cbo_Motivo_Prestamo, 3) & "','" & Left(Combo1, 2) & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(StrSQL, cCONNECT)
GridEX1.SetFocus

GridEX1.Columns("Cod_Fabrica").Width = 0
      
GridEX1.Columns("Codigo").Width = 800
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Apellidos_Nombres").Width = 2500
GridEX1.Columns("Apellidos_Nombres").Caption = "Apellidos y Nombres"
GridEX1.Columns("Apellidos_Nombres").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Sec").Width = 500
GridEX1.Columns("Sec").Caption = "Sec"
GridEX1.Columns("Sec").HeaderAlignment = jgexAlignCenter
    
GridEX1.Columns("Monto_Prestamo").Width = 1000
GridEX1.Columns("Monto_Prestamo").Caption = "Prestamo"
GridEX1.Columns("Monto_Prestamo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Monto_Pagado").Width = 1200
GridEX1.Columns("Monto_Pagado").Caption = "Monto Pagado"
GridEX1.Columns("Monto_Pagado").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Nro_Cuotas").Width = 800
GridEX1.Columns("Nro_Cuotas").Caption = "NºCuota"
GridEX1.Columns("Nro_Cuotas").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Flg_Status").Width = 800
GridEX1.Columns("Flg_Status").Caption = "Status"
GridEX1.Columns("Flg_Status").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Motivo").Width = 1200
GridEX1.Columns("Motivo").Caption = "Motivo"
GridEX1.Columns("Motivo").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Aplicacion").Width = 1200
GridEX1.Columns("Aplicacion").Caption = "Aplicacion"
GridEX1.Columns("Aplicacion").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Saldo").Width = 800
GridEX1.Columns("Saldo").Caption = "Saldo"
GridEX1.Columns("Saldo").HeaderAlignment = jgexAlignCenter
   
frmPosicionCtaCte.Visible = False
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
    '        Call Me.BUSCA_SEMANA(3)
        Else
    '        Call Me.BUSCA_SEMANA(1)
        End If
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub TxtSemanaPosic_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.TxtSemanaPosic.Text) = "" Then
            Call Me.BUSCA_SEMANAPOSIC(3)
        Else
            Call Me.BUSCA_SEMANAPOSIC(1)
        End If
    Else
        Call SoloNumeros(Me.TxtSemanaPosic, KeyAscii, False, 0, 2)
    End If
End Sub


Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtCod_Trabajador.SetFocus
End If
End Sub

Private Sub Eliminar()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar El Prestamo Personal"
    
    If MsgBox("Eliminar El Prestamo Del Personal", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    StrSQL = "EXEC Rh_Up_Prestamo_Personal 'D','" & _
                                            GridEX1.Value(GridEX1.Columns("CoD_FABRICA").Index) & "','" & _
                                            Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & _
                                            Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & _
                                            GridEX1.Value(GridEX1.Columns("Sec").Index) & _
                                            "', 0, 0, '', '', '', '', '', '', '', '', '', '', '', '" & vusu & "'"
 
    ExecuteSQL cCONNECT, StrSQL
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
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
    ErrorHandler err, "Reporte"
End Sub


Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    StrSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_Empresa WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: StrSQL = StrSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: StrSQL = StrSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = StrSQL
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
Private Sub BuscaFabricaPosic(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    StrSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_Empresa WHERE "
    TxtCod_FabricaPosic = Trim(TxtCod_FabricaPosic)
    TxtNom_FabricaPosic = Trim(TxtNom_FabricaPosic)
    sField = TxtCod_FabricaPosic
    Select Case Opcion
    Case 1: StrSQL = StrSQL & "Cod_Fabrica like '%" & TxtCod_FabricaPosic & "%'"
    Case 2: StrSQL = StrSQL & "Des_Fabrica like '%" & TxtNom_FabricaPosic & "%'"
    End Select
    
    TxtCod_FabricaPosic = ""
    TxtNom_FabricaPosic = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = StrSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_FabricaPosic = rstAux!Cod_Fabrica
            TxtNom_FabricaPosic = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                TxtCod_FabricaPosic.Enabled = False
                TxtNom_FabricaPosic.Enabled = False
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
    
    StrSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_Empresa WHERE "
    Text4 = Trim(Text4)
    Text3 = Trim(Text3)
    sField = Text4
    Select Case Opcion
    Case 1: StrSQL = StrSQL & "Cod_Fabrica like '%" & Text4 & "%'"
    Case 2: StrSQL = StrSQL & "Des_Fabrica like '%" & Text3 & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = StrSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Text4 = rstAux!Cod_Fabrica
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
    
    StrSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_Empresa WHERE "
    Txt_Cod_Fabrica = Trim(Txt_Cod_Fabrica)
    Txt_Nomfabrica = Trim(Txt_Nomfabrica)
    sField = Txt_Cod_Fabrica
    Select Case Opcion
    Case 1: StrSQL = StrSQL & "Cod_Fabrica like '%" & Txt_Cod_Fabrica & "%'"
    Case 2: StrSQL = StrSQL & "Des_Fabrica like '%" & Txt_Nomfabrica & "%'"
    End Select
    
    Txt_Cod_Fabrica = ""
    Txt_Nomfabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = StrSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Cod_Fabrica = rstAux!Cod_Fabrica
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

Sub Grabar()
Dim StrSQL As String
On Error GoTo hand

sTit = "Desea Cambiar De Status"

If MsgBox("Desea Cambiar De Status Al Prestamo", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub

StrSQL = "EXEC Rh_Prestamo_Personal_Cambio_Estatus '" & GridEX1.Value(GridEX1.Columns("CoD_FABRICA").Index) & "','" & _
                                                        Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1) & "','" & _
                                                        Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4) & "','" & _
                                                        GridEX1.Value(GridEX1.Columns("SEC").Index) & "','" & _
                                                        vusu & "'"

Call ExecuteSQL(cCONNECT, StrSQL)
Exit Sub
hand:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cambio Estatus"
End Sub

Sub ReportePreLiqui()
Dim StrSQL As String
Dim adors As ADODB.Recordset
Dim sEmpresa As String
Dim uu As Object
Dim STIPO As String
On Error GoTo Fall
    If UCase(Trim(Me.TxtTip_Trabajador.Text)) = "E" Then STIPO = "EMPLEADOS" Else STIPO = "OBREROS"
    
    StrSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sEmpresa = DevuelveCampo(StrSQL, cCONNECT)
    
    StrSQL = "RH_MUESTRA_SALDOS_CTACTE_GENERAL '" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Trim(Me.TxtTip_Trabajador.Text) & "'"
Set adors = CargarRecordSetDesconectado(StrSQL, cCONNECT)

Set uu = CreateObject("Excel.Application")
    uu.Workbooks.Open vRuta & "\Rpt_MuesPreLiqui.XLT"
    uu.Visible = True
    uu.DisplayAlerts = False
    uu.Run "Reporte", sEmpresa, adors, STIPO, Me.TxtNom_Fabrica.Text
Set uu = Nothing
Exit Sub
Fall:
Set uu = Nothing
MsgBox err.Description
End Sub

Private Sub TxtTip_TrabajadorPosic_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.TxtTip_TrabajadorPosic.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If

        If UCase(Trim(Me.TxtTip_TrabajadorPosic.Text)) = "O" Then
            frmAnoMesPosic.Visible = False
            frmAnoSemanaPosic.Visible = True
            TxtAnoPosic.Text = ""
            TxtSemanaPosic.Text = ""
            LblFec_SemanaPosic.Caption = ""
            TxtAnoPosic.SetFocus
        Else
            frmAnoMesPosic.Visible = True
            frmAnoSemanaPosic.Visible = False
            dtanomesPosic.Value = Date
            
            dtanomesPosic.SetFocus
        End If
    End If
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand

    Select Case Tipo
        Case 1:
            StrSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.TxtTip_TrabajadorPosic.Text) & "' and Cod_Fabrica='" & Trim(Me.TxtCod_FabricaPosic.Text) & "'"
            Me.TxtDes_TrabajadorPosic.Text = Trim(DevuelveCampo(StrSQL, cCONNECT))
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.TxtDes_TrabajadorPosic) & "% ' and Cod_Fabrica='" & Trim(Me.TxtCod_FabricaPosic.Text) & "' ORDER BY Descripción"
            Else
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla Where  Cod_Fabrica='" & Trim(Me.TxtCod_FabricaPosic.Text) & "' ORDER BY Descripción"
            End If
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                Me.TxtTip_TrabajadorPosic = Trim(Codigo)
                Me.TxtDes_TrabajadorPosic = Trim(Descripcion)
            End If
            Set oTipo = Nothing
            Set rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Sub TrasladarSaldos()
Dim StrSQL As String
On Error GoTo hand

sTit = "Traslado de Descuentos"

If MsgBox("Desea Trasladar Descuentos", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub

StrSQL = "EXEC RH_TRASLADA_DESCUENTOS_PERSONAL_CAMBIO_MODALIDAD '" & GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index) & "','" & _
                                                        Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1) & "','" & _
                                                        Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4) & "','" & _
                                                        vusu & "'"

Call ExecuteSQL(cCONNECT, StrSQL)
Exit Sub
hand:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cambio Estatus"
End Sub
