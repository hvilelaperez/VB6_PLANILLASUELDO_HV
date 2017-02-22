VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_MantenimientoSubsidios 
   Caption         =   "Mantenimiento Subsidios"
   ClientHeight    =   8310
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14505
   LinkTopic       =   "Form1"
   ScaleHeight     =   8310
   ScaleWidth      =   14505
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox FrmDatosAdicionales 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   330
      Left            =   120
      ScaleHeight     =   300
      ScaleWidth      =   10470
      TabIndex        =   68
      Top             =   8400
      Visible         =   0   'False
      Width           =   10500
      Begin VB.PictureBox Frm1 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   4995
         Left            =   -10
         ScaleHeight     =   4965
         ScaleWidth      =   7695
         TabIndex        =   69
         Top             =   -10
         Width           =   7720
         Begin VB.CommandButton CmdDatos_Guardar 
            Caption         =   "&Guardar"
            Height          =   340
            Left            =   5250
            TabIndex        =   91
            Top             =   4440
            Width           =   1095
         End
         Begin VB.Frame FrmDatos_Cobranza 
            Caption         =   " Datos Cobranza"
            Height          =   1685
            Left            =   120
            TabIndex        =   82
            Top             =   2365
            Width           =   7455
            Begin VB.TextBox TxtD_Observacion 
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   108
               Top             =   1200
               Width           =   5640
            End
            Begin VB.TextBox TxtDC_Des_Banco 
               BackColor       =   &H80000014&
               Height          =   285
               Left            =   2085
               MaxLength       =   30
               TabIndex        =   87
               Top             =   340
               Width           =   1725
            End
            Begin VB.TextBox TxtDC_Cod_Banco 
               BackColor       =   &H80000014&
               Height          =   285
               Left            =   1680
               MaxLength       =   3
               TabIndex        =   86
               Top             =   340
               Width           =   375
            End
            Begin VB.TextBox TxtDC_Depositado 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1680
               MaxLength       =   15
               TabIndex        =   89
               Top             =   780
               Width           =   1290
            End
            Begin MSComCtl2.DTPicker DptDC_Fecha 
               Height          =   285
               Left            =   6000
               TabIndex        =   88
               Top             =   340
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   503
               _Version        =   393216
               Format          =   109903873
               CurrentDate     =   42713
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "Observación"
               Height          =   195
               Index           =   10
               Left            =   240
               TabIndex        =   110
               Top             =   1215
               Width           =   900
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   ":"
               Height          =   195
               Index           =   19
               Left            =   1530
               TabIndex        =   109
               Top             =   1215
               Width           =   45
            End
            Begin VB.Label LblDC_ADepositar 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "9,999.00"
               ForeColor       =   &H80000011&
               Height          =   195
               Left            =   6680
               TabIndex        =   105
               Top             =   795
               Width           =   630
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   ":"
               Height          =   195
               Index           =   17
               Left            =   1530
               TabIndex        =   101
               Top             =   795
               Width           =   45
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   ":"
               Height          =   195
               Index           =   16
               Left            =   1530
               TabIndex        =   100
               Top             =   360
               Width           =   45
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   ":"
               ForeColor       =   &H80000011&
               Height          =   195
               Index           =   15
               Left            =   5850
               TabIndex        =   99
               Top             =   795
               Width           =   45
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   ":"
               Height          =   195
               Index           =   14
               Left            =   5850
               TabIndex        =   98
               Top             =   360
               Width           =   45
            End
            Begin VB.Label Lbl1 
               Caption         =   "Banco"
               Height          =   255
               Index           =   7
               Left            =   240
               TabIndex        =   90
               Top             =   360
               Width           =   495
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "Pendiente a Depositar"
               ForeColor       =   &H80000011&
               Height          =   195
               Index           =   9
               Left            =   4080
               TabIndex        =   85
               Top             =   795
               Width           =   1575
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "Total Depositado"
               Height          =   195
               Index           =   8
               Left            =   240
               TabIndex        =   84
               Top             =   795
               Width           =   1215
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "Fecha de Cobranza"
               Height          =   195
               Index           =   4
               Left            =   4080
               TabIndex        =   83
               Top             =   360
               Width           =   1395
            End
         End
         Begin VB.Frame FrmDatos_Expediente 
            Caption         =   " Datos Expediente "
            Height          =   1250
            Left            =   120
            TabIndex        =   76
            Top             =   960
            Width           =   7455
            Begin VB.TextBox TxtDE_Numero 
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   80
               Top             =   340
               Width           =   2130
            End
            Begin MSComCtl2.DTPicker DptDE_Fecha 
               Height          =   285
               Left            =   6000
               TabIndex        =   78
               Top             =   340
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   503
               _Version        =   393216
               Format          =   109903873
               CurrentDate     =   42713
            End
            Begin VB.Label LblDE_Monto 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "9,999.00"
               ForeColor       =   &H80000011&
               Height          =   195
               Left            =   6680
               TabIndex        =   106
               Top             =   795
               Width           =   630
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   ":"
               Height          =   195
               Index           =   13
               Left            =   1530
               TabIndex        =   97
               Top             =   360
               Width           =   45
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   ":"
               ForeColor       =   &H80000011&
               Height          =   195
               Index           =   12
               Left            =   5850
               TabIndex        =   96
               Top             =   795
               Width           =   45
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   ":"
               Height          =   195
               Index           =   11
               Left            =   5850
               TabIndex        =   95
               Top             =   360
               Width           =   45
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "Monto del Expediente"
               ForeColor       =   &H80000011&
               Height          =   195
               Index           =   6
               Left            =   4080
               TabIndex        =   81
               Top             =   795
               Width           =   1545
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "Expediente Nro."
               Height          =   195
               Index           =   5
               Left            =   240
               TabIndex        =   79
               Top             =   360
               Width           =   1140
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "Fecha de Presentación"
               Height          =   195
               Index           =   3
               Left            =   4080
               TabIndex        =   77
               Top             =   360
               Width           =   1650
            End
         End
         Begin VB.TextBox TxtD_Importe 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1800
            MaxLength       =   10
            TabIndex        =   73
            Top             =   540
            Width           =   1290
         End
         Begin VB.CommandButton CmdDatos_Cerrar 
            Caption         =   "&Cerrar"
            Height          =   340
            Left            =   6390
            TabIndex        =   70
            Top             =   4440
            Width           =   1095
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   ":"
            ForeColor       =   &H80000011&
            Height          =   195
            Index           =   23
            Left            =   4800
            TabIndex        =   107
            Top             =   555
            Width           =   45
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   ":"
            ForeColor       =   &H80000011&
            Height          =   195
            Index           =   22
            Left            =   6645
            TabIndex        =   104
            Top             =   555
            Width           =   45
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   ":"
            ForeColor       =   &H80000011&
            Height          =   195
            Index           =   21
            Left            =   4755
            TabIndex        =   103
            Top             =   3315
            Width           =   45
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   ":"
            Height          =   195
            Index           =   18
            Left            =   1650
            TabIndex        =   102
            Top             =   555
            Width           =   45
         End
         Begin VB.Label LblDias 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "0"
            ForeColor       =   &H80000011&
            Height          =   195
            Left            =   5295
            TabIndex        =   94
            Top             =   555
            Width           =   90
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "Cant. Dias"
            ForeColor       =   &H80000011&
            Height          =   195
            Index           =   1
            Left            =   3840
            TabIndex        =   93
            Top             =   555
            Width           =   735
         End
         Begin VB.Label LblTotal 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "9,999.00"
            ForeColor       =   &H80000011&
            Height          =   195
            Left            =   6880
            TabIndex        =   0
            Top             =   555
            Width           =   630
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "Total "
            ForeColor       =   &H80000011&
            Height          =   195
            Index           =   20
            Left            =   6075
            TabIndex        =   92
            Top             =   555
            Width           =   405
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "SUBSIDIO"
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
            Height          =   165
            Index           =   1
            Left            =   150
            TabIndex        =   75
            Top             =   4620
            Width           =   765
         End
         Begin VB.Label LblTitulo 
            AutoSize        =   -1  'True
            Caption         =   "TRABAJADOR"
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
            Height          =   165
            Index           =   0
            Left            =   150
            TabIndex        =   74
            Top             =   4455
            Width           =   1080
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "Importe Subd. Diario"
            Height          =   195
            Index           =   2
            Left            =   120
            TabIndex        =   72
            Top             =   555
            Width           =   1440
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   1
            X1              =   120
            X2              =   7530
            Y1              =   4275
            Y2              =   4275
         End
         Begin VB.Label Lbl1 
            Alignment       =   2  'Center
            Caption         =   "DATOS ADICIONALES"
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
            TabIndex        =   71
            Top             =   60
            Width           =   7650
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   0
            X1              =   0
            X2              =   7980
            Y1              =   270
            Y2              =   270
         End
      End
   End
   Begin VB.CommandButton CMD_VER_GESTANTE 
      Caption         =   "Ver Madres Gestantes"
      Height          =   495
      Left            =   12840
      TabIndex        =   67
      Top             =   7680
      Width           =   1455
   End
   Begin VB.Frame Frame3 
      Height          =   1395
      Left            =   4560
      TabIndex        =   62
      Top             =   4380
      Visible         =   0   'False
      Width           =   6495
      Begin VB.CommandButton Command2 
         Caption         =   "Aceptar"
         Height          =   375
         Left            =   1680
         TabIndex        =   66
         Top             =   840
         Width           =   1695
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Cancelar"
         Height          =   375
         Left            =   3465
         TabIndex        =   65
         Top             =   840
         Width           =   1695
      End
      Begin VB.TextBox TXTCITT 
         Height          =   315
         Left            =   1530
         TabIndex        =   63
         Top             =   360
         Width           =   4785
      End
      Begin VB.Label Label18 
         Caption         =   "Nro_CITT"
         Height          =   255
         Left            =   150
         TabIndex        =   64
         Top             =   390
         Width           =   1215
      End
   End
   Begin VB.Frame fraIngreso 
      Height          =   6930
      Left            =   4440
      TabIndex        =   18
      Top             =   450
      Visible         =   0   'False
      Width           =   6720
      Begin VB.TextBox Text1 
         Height          =   315
         Left            =   1650
         TabIndex        =   118
         Top             =   3420
         Width           =   4785
      End
      Begin VB.Frame Frame4 
         Height          =   615
         Left            =   240
         TabIndex        =   111
         Top             =   5670
         Width           =   6255
         Begin VB.CheckBox Ck_No_Transmitido 
            Caption         =   "No"
            Height          =   255
            Left            =   5520
            TabIndex        =   117
            Top             =   240
            Width           =   615
         End
         Begin VB.CheckBox Ck_Transmitido 
            Caption         =   "SI"
            Height          =   255
            Left            =   4920
            TabIndex        =   116
            Top             =   240
            Width           =   495
         End
         Begin VB.CheckBox Ck_Atencion_Privado 
            Caption         =   "Particular"
            Height          =   255
            Left            =   2520
            TabIndex        =   114
            Top             =   240
            Width           =   1095
         End
         Begin VB.CheckBox Ck_Atencion_EsSalud 
            Caption         =   "EsSALUD"
            Height          =   255
            Left            =   1200
            TabIndex        =   113
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label Label21 
            Caption         =   "Canjeado:"
            Height          =   255
            Left            =   3960
            TabIndex        =   115
            Top             =   240
            Width           =   960
         End
         Begin VB.Line Line2 
            BorderWidth     =   2
            X1              =   3720
            X2              =   3720
            Y1              =   240
            Y2              =   480
         End
         Begin VB.Label Label20 
            Caption         =   "Tip. Atencion:"
            Height          =   255
            Left            =   120
            TabIndex        =   112
            Top             =   240
            Width           =   1200
         End
      End
      Begin VB.Frame Frame2 
         Height          =   600
         Left            =   1680
         TabIndex        =   59
         Top             =   4170
         Visible         =   0   'False
         Width           =   4800
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   315
            Left            =   3240
            TabIndex        =   61
            Top             =   180
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   109903873
            CurrentDate     =   39093
         End
         Begin VB.Label Label19 
            Caption         =   "Fecha Original de Subsidio Continuo :"
            Height          =   255
            Left            =   360
            TabIndex        =   60
            Top             =   240
            Width           =   2745
         End
      End
      Begin VB.CheckBox chkContinuado 
         Caption         =   "Continuado"
         Height          =   255
         Left            =   3480
         TabIndex        =   56
         Top             =   3870
         Width           =   1335
      End
      Begin VB.TextBox txtDesNaturalezaLesion 
         Height          =   300
         Left            =   2130
         TabIndex        =   53
         Top             =   3090
         Width           =   4335
      End
      Begin VB.TextBox txtCodNaturalezaLesion 
         Height          =   285
         Left            =   1650
         TabIndex        =   52
         Top             =   3090
         Width           =   465
      End
      Begin VB.TextBox txtDesParteLesionada 
         Height          =   285
         Left            =   2145
         TabIndex        =   51
         Top             =   2730
         Width           =   4305
      End
      Begin VB.TextBox txtCodParteLesionada 
         Height          =   285
         Left            =   1650
         TabIndex        =   50
         Top             =   2730
         Width           =   480
      End
      Begin VB.Frame fraPlanillaAsociada 
         Height          =   930
         Left            =   240
         TabIndex        =   44
         Top             =   4740
         Visible         =   0   'False
         Width           =   6240
         Begin VB.TextBox txtDesPlanilla 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1875
            TabIndex        =   49
            Top             =   540
            Width           =   4245
         End
         Begin VB.TextBox txtNumPlanilla 
            Height          =   285
            Left            =   1875
            TabIndex        =   46
            Top             =   210
            Width           =   1215
         End
         Begin VB.Label Label15 
            Caption         =   "Descripción Planilla"
            Height          =   255
            Left            =   120
            TabIndex        =   48
            Top             =   570
            Width           =   1560
         End
         Begin VB.Label Label14 
            Caption         =   "Num. Planilla Asociada"
            Height          =   255
            Left            =   120
            TabIndex        =   45
            Top             =   240
            Width           =   1665
         End
      End
      Begin VB.CheckBox chkExtemporaneo 
         Caption         =   "Extemporaneo"
         Height          =   255
         Left            =   4920
         TabIndex        =   43
         Top             =   3870
         Width           =   1335
      End
      Begin VB.TextBox txtCodConcepAsis 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1650
         TabIndex        =   41
         Top             =   1290
         Width           =   4830
      End
      Begin VB.TextBox TxtNom_Trabajador2 
         Height          =   285
         Left            =   3090
         TabIndex        =   22
         Top             =   570
         Width           =   3390
      End
      Begin VB.TextBox TxtCod_Trabajador2 
         Height          =   285
         Left            =   2190
         TabIndex        =   21
         Top             =   570
         Width           =   855
      End
      Begin VB.TextBox TxtTip_Trabajador2 
         Height          =   285
         Left            =   1650
         TabIndex        =   20
         Top             =   570
         Width           =   495
      End
      Begin MSComCtl2.DTPicker dtpFin 
         Height          =   315
         Left            =   5010
         TabIndex        =   25
         Top             =   1650
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   109903873
         CurrentDate     =   39093
      End
      Begin VB.ComboBox Cbo_Tipo 
         Height          =   315
         Left            =   1650
         TabIndex        =   23
         Top             =   930
         Width           =   4830
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "Cancelar"
         Height          =   375
         Left            =   3480
         TabIndex        =   29
         Top             =   6390
         Width           =   1695
      End
      Begin VB.CommandButton cmdAceptar 
         Caption         =   "Aceptar"
         Height          =   375
         Left            =   1680
         TabIndex        =   28
         Top             =   6390
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1650
         TabIndex        =   24
         Top             =   1650
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   109903873
         CurrentDate     =   39092
      End
      Begin VB.TextBox txtNroCITT 
         Height          =   315
         Left            =   1650
         TabIndex        =   26
         Top             =   2010
         Width           =   4785
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   315
         Left            =   1650
         TabIndex        =   27
         Top             =   2370
         Width           =   4785
      End
      Begin VB.TextBox txtSecSub 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5940
         TabIndex        =   19
         Top             =   200
         Width           =   525
      End
      Begin MSComCtl2.DTPicker dtpFechaRecepcion 
         Height          =   300
         Left            =   1680
         TabIndex        =   47
         Top             =   3870
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   529
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   109903875
         CurrentDate     =   39126
      End
      Begin VB.Label Label22 
         Caption         =   "Nro. Expediente"
         Height          =   255
         Left            =   240
         TabIndex        =   119
         Top             =   3510
         Width           =   1215
      End
      Begin VB.Label Label17 
         Caption         =   "Naturaleza Lesión"
         Height          =   210
         Left            =   240
         TabIndex        =   55
         Top             =   3150
         Width           =   1305
      End
      Begin VB.Label Label16 
         Caption         =   "Parte Lesionada"
         Height          =   285
         Left            =   240
         TabIndex        =   54
         Top             =   2805
         Width           =   1185
      End
      Begin VB.Label Label13 
         Caption         =   "Fecha Recepción Documentos"
         Height          =   375
         Left            =   240
         TabIndex        =   42
         Top             =   3810
         Width           =   1335
      End
      Begin VB.Label Label12 
         Caption         =   "Cod Concep Asis"
         Height          =   255
         Left            =   240
         TabIndex        =   40
         Top             =   1350
         Width           =   1215
      End
      Begin VB.Label Label11 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   240
         TabIndex        =   36
         Top             =   570
         Width           =   975
      End
      Begin VB.Label Label10 
         Caption         =   "Observaciones"
         Height          =   255
         Left            =   240
         TabIndex        =   35
         Top             =   2445
         Width           =   1215
      End
      Begin VB.Label Label8 
         Caption         =   "Nro_CITT"
         Height          =   255
         Left            =   240
         TabIndex        =   34
         Top             =   2100
         Width           =   1215
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Fin"
         Height          =   255
         Left            =   4080
         TabIndex        =   33
         Top             =   1770
         Width           =   1215
      End
      Begin VB.Label Label6 
         Caption         =   "Fecha Inicio"
         Height          =   255
         Left            =   240
         TabIndex        =   32
         Top             =   1740
         Width           =   1215
      End
      Begin VB.Label Label5 
         Caption         =   "Tipo Subsidio"
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   990
         Width           =   1095
      End
      Begin VB.Label Label4 
         Caption         =   "Secuencia"
         Height          =   255
         Left            =   4920
         TabIndex        =   30
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1750
      Left            =   120
      TabIndex        =   1
      Top             =   50
      Width           =   14295
      Begin VB.TextBox txtano 
         Height          =   285
         Left            =   9000
         TabIndex        =   57
         Top             =   960
         Width           =   690
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Fabrica y Tipo Trabajador"
         Height          =   375
         Left            =   240
         TabIndex        =   39
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   240
         TabIndex        =   38
         Top             =   840
         Width           =   1455
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Centro Costo"
         Height          =   255
         Left            =   240
         TabIndex        =   37
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   3480
         TabIndex        =   4
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   4210
         TabIndex        =   5
         Top             =   600
         Width           =   1695
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   4200
         TabIndex        =   3
         Top             =   255
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3480
         MaxLength       =   3
         TabIndex        =   2
         Top             =   255
         Width           =   705
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   4440
         TabIndex        =   11
         Top             =   1320
         Width           =   3495
      End
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   3480
         MaxLength       =   5
         TabIndex        =   10
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   4755
         TabIndex        =   9
         Top             =   975
         Width           =   3165
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   3915
         MaxLength       =   4
         TabIndex        =   8
         Top             =   975
         Width           =   780
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   3480
         MaxLength       =   1
         TabIndex        =   7
         Top             =   975
         Width           =   420
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   11160
         TabIndex        =   6
         Top             =   600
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
      Begin VB.Label lblano 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   8520
         TabIndex        =   58
         Top             =   1020
         Width           =   330
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   2160
         TabIndex        =   15
         Top             =   600
         Width           =   1125
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   2160
         TabIndex        =   14
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label2 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   2160
         TabIndex        =   13
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   2160
         TabIndex        =   12
         Top             =   960
         Width           =   810
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5535
      Left            =   120
      TabIndex        =   16
      Top             =   1920
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   9763
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frm_Mantenimiento_Subsidios.frx":0000
      Column(2)       =   "frm_Mantenimiento_Subsidios.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frm_Mantenimiento_Subsidios.frx":016C
      FormatStyle(2)  =   "frm_Mantenimiento_Subsidios.frx":02A4
      FormatStyle(3)  =   "frm_Mantenimiento_Subsidios.frx":0354
      FormatStyle(4)  =   "frm_Mantenimiento_Subsidios.frx":0408
      FormatStyle(5)  =   "frm_Mantenimiento_Subsidios.frx":04E0
      FormatStyle(6)  =   "frm_Mantenimiento_Subsidios.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frm_Mantenimiento_Subsidios.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   300
      TabIndex        =   17
      Top             =   7680
      Width           =   11235
      _ExtentX        =   19817
      _ExtentY        =   900
      Custom          =   $"frm_Mantenimiento_Subsidios.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   100
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   8880
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_MantenimientoSubsidios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim o_Excel     As Object
'Dim o_Libro     As Object
'Dim o_Hoja      As Object
Dim Fila        As Integer
Dim Columna     As Integer
Public codigo      As String
Public Descripcion As String
Public TipoAdd     As String
Public strSQL As String
Dim sOpcion As String
Dim buscarPor As String
Dim Accion As String
Dim TReporte As String
Dim NumPlani As Integer
Dim Tip_Atencion As String
Dim Tip_Transmitido As String


 
Private Sub Habilitar(Estado As Boolean)
    Dim sSeguridad  As String
    GridEX1.Enabled = Estado
    Frame1.Enabled = Estado
    CMD_VER_GESTANTE.Enabled = Estado
    
    If Estado = False Then
       FunctButt2.FunctionsUser = ""
    Else
       sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
       FunctButt2.FunctionsUser = sSeguridad
    End If
    
    Frame3.Visible = False
    fraIngreso.Visible = False
    FrmDatosAdicionales.Visible = False
    
End Sub

Private Sub LimpiarDatoAdic()
    TxtDE_Numero.Text = "": DptDE_Fecha.Value = Date: LblDE_Monto.Caption = "0.00"
    
    TxtDC_Cod_Banco.Text = "": TxtDC_Des_Banco.Text = "": DptDC_Fecha.Value = Date
    TxtDC_Depositado.Text = "0.00": LblDC_ADepositar.Caption = "0.00"
    
    TxtD_Importe.Text = "0.00": LblDias.Caption = "": LblTotal.Caption = "0.00"
    TxtD_Observacion.Text = ""
    
    LblTitulo(0).Caption = ""
    LblTitulo(1).Caption = ""
    
End Sub

'
'Private Sub Cbo_Tipo_Change()
'BuscaConceptoAsistencia
'
'End Sub

Private Sub Cbo_Tipo_Click()
    chkContinuado.Value = 0
    If Left(Cbo_Tipo, 2) <> 4 Then
        chkContinuado.Visible = True
    Else
        chkContinuado.Visible = False
    End If
    
    '==> CONCEPTO DE ASISTENCIA QUE TIENE EL SUBSIDIO
    strSQL = " SELECT  TOP 1 Cod_concepAsist  FROM   AS_Conceptos WHERE Tip_Subsidio = '" & Left(Cbo_Tipo, 2) & "'  AND Cod_Fabrica = '" & Txtcod_Fabrica & "'"
    
    txtCodConcepAsis = DevuelveCampo(strSQL, cCONNECT)
End Sub

Private Sub Cbo_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
BuscaConceptoAsistencia
dtpInicio.SetFocus
End If
End Sub



Private Sub chkContinuado_Click()
If chkContinuado.Value = 1 Then
    Frame2.Visible = True
    DTPicker1.Value = Date
Else
    Frame2.Visible = False
End If

End Sub

Private Sub chkExtemporaneo_Click()
If chkExtemporaneo.Value = 1 Then
fraPlanillaAsociada.Visible = True
txtNumPlanilla.SetFocus
Else
txtNumPlanilla.Text = ""
fraPlanillaAsociada.Visible = False
NumPlani = 0
End If
End Sub

 
Private Sub Ck_Atencion_EsSalud_Click()
If Ck_Atencion_EsSalud.Value = 1 Then
    Ck_Atencion_Privado.Value = 0
    Tip_Atencion = "E"
End If


End Sub

Private Sub Ck_Atencion_Privado_Click()
If Ck_Atencion_Privado.Value = 1 Then
    Ck_Atencion_EsSalud.Value = 0
     Tip_Atencion = "P"
End If

End Sub

Private Sub Ck_No_Transmitido_Click()
If Ck_No_Transmitido.Value = 1 Then
    Ck_Transmitido.Value = 0
    Tip_Transmitido = "N"
End If
End Sub

Private Sub Ck_Transmitido_Click()
If Ck_Transmitido.Value = 1 Then
    Ck_No_Transmitido.Value = 0
    Tip_Transmitido = "S"
End If
End Sub

Private Sub CMD_VER_GESTANTE_Click()

Dim rs As New ADODB.Recordset
Dim misql As String

Set o_Excel = CreateObject("Excel.Application")

misql = "select (t.Tip_Trabajador + '-' + t.Cod_Trabajador) AS Codigo " _
        & ",(t.Apellido_Paterno + ' ' + t.Apellido_Materno + ' ' + t.Nombre_Trabajador) as Trabajador" _
        & ",r.Des_Subsidio" _
        & ",COALESCE(s.fecha_inicio_gestacion,'01/01/1900') AS  fecha_inicio_gestacion" _
        & ",COALESCE(s.fecha_fin_gestacion,'01/01/1900') AS fecha_fin_gestacion" _
        & ",a.RH_Des_Area AS area" _
        & ",DBO.RH_MUESTRA_ESTABLECIMIENTO_TRABAJADOR(t.TIP_TRABAJADOR,t.COD_TRABAJADOR,t.COD_FABRICA) AS ESTABLECIMIENTO" _
        & " from RH_Subsidio s" _
        & " INNER JOIN TG_OPERARIO t ON s.Cod_Trabajador = t.Cod_Trabajador and s.Tip_Trabajador = t.Tip_Trabajador" _
        & " INNER JOIN RH_Tipo_Subsidio r ON s.Tip_Subsidio =r.Tip_Subsidio" _
        & " INNER JOIN RH_CAP_AREA a ON t.RH_Cod_Area = a.RH_Cod_Area" _
        & " WHERE s.Tip_Subsidio = '02'" _
        & " AND s.Tip_Trabajador = '" & Trim(Txt_Tipo.Text) & "'" _
        & " AND s.Cod_Fabrica = '" & Trim(Txtcod_Fabrica.Text) & "'"
        
Set rs = New ADODB.Recordset
rs.CursorLocation = adUseClient
rs.Open misql, cCONNECT, adOpenDynamic, adLockOptimistic

o_Excel.Workbooks.Open vRuta & "\RPT_MADRES_GESTANTES_SUBSIDIO"

If InStr(cCONNECT, "PRECOTEX") > 0 Then
    o_Excel.ActiveWorkbook.Sheets(2).Select
End If
If InStr(cCONNECT, "ONLY") > 0 Then
    o_Excel.ActiveWorkbook.Sheets(1).Select
End If
If InStr(cCONNECT, "SMART") > 0 Then
    o_Excel.ActiveWorkbook.Sheets(3).Select
End If
If InStr(cCONNECT, "VYD") > 0 Then
    o_Excel.ActiveWorkbook.Sheets(4).Select
End If

Fila = 5

If rs.RecordCount > 0 Then

    rs.MoveFirst
    While rs.EOF = False
        o_Excel.Cells(Fila, 1) = Trim(rs("Codigo").Value)
        o_Excel.Cells(Fila, 2) = Trim(rs("Trabajador").Value)
        o_Excel.Cells(Fila, 3) = Trim(rs("Des_Subsidio").Value)
        If Year(CDate(rs("fecha_inicio_gestacion").Value)) <> 1900 Then
            o_Excel.Cells(Fila, 4) = "'" & Format(rs("fecha_inicio_gestacion").Value, "dd-mm-yyyy")
        Else
            o_Excel.Cells(Fila, 4) = ""
        End If
        If Year(CDate(rs("fecha_fin_gestacion").Value)) <> 1900 Then
            o_Excel.Cells(Fila, 5) = "'" & Format(rs("fecha_fin_gestacion").Value, "dd-mm-yyyy")
        Else
            o_Excel.Cells(Fila, 5) = ""
        End If
    
        o_Excel.Cells(Fila, 6) = Trim(rs("area").Value)
        o_Excel.Cells(Fila, 7) = Trim(rs("ESTABLECIMIENTO").Value)
        rs.MoveNext
        Fila = Fila + 1
    Wend
End If

o_Excel.Range("A5:G" & Trim(Str(Val(Fila - 1))) & "").Borders.LineStyle = 1

o_Excel.Visible = True
Set rs = Nothing
Set o_Excel = Nothing

End Sub

Private Sub CmdDatos_Cerrar_Click()
    Call Habilitar(True)
End Sub

Private Sub CmdDatos_Guardar_Click()
       
    If MsgBox("Esta seguro de Guardar los Cambios..", vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
        
    strSQL = "EXEC RH_MAN_SUBSIDIO_DATOS_ADICIONALES  '" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("tip_trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Sec_Subsidio").Index) & "'," & _
             "'" & Trim(TxtDE_Numero.Text) & "','" & DptDE_Fecha.Value & "'," & CDbl(LblDE_Monto.Caption) & "," & _
             "'" & Trim(TxtDC_Cod_Banco.Text) & "','" & DptDC_Fecha.Value & "'," & CDbl(TxtDC_Depositado.Text) & "," & _
             "" & CDbl(TxtD_Importe.Text) & ",'" & Trim(TxtD_Observacion.Text) & "'"
         
    Call ExecuteSQL(cCONNECT, strSQL)
    Call Habilitar(True)
    Call mostrar
        
End Sub

Private Sub Command1_Click()
Frame3.Visible = False
End Sub

Private Sub Command2_Click()
  
    strSQL = "EXEC RH_MAN_SUBSIDIO_CITT  '" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("tip_trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_trabajador").Index) & _
         "','" & GridEX1.Value(GridEX1.Columns("Sec_Subsidio").Index) & "','" & TXTCITT.Text & "'"
         
    Call ExecuteSQL(cCONNECT, strSQL)
    Frame3.Visible = False
    mostrar

End Sub


Private Sub DptDC_Fecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        TxtDC_Depositado.SelStart = 0: TxtDC_Depositado.SelLength = 50: TxtDC_Depositado.SetFocus
    End If
End Sub


Private Sub DptDE_Fecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        TxtDC_Cod_Banco.SelStart = 0: TxtDC_Cod_Banco.SelLength = 50: TxtDC_Cod_Banco.SetFocus
    End If
End Sub


'Private Sub Command3_Click()
'If txtNumPlanilla <> "" Then
'fraPlanillaAsociada.Visible = False
'NumPlani = txtNumPlanilla
'Else
'MsgBox ("Ingrese el numero de planilla asociada")
'NumPlani = 0
'End If
'End Sub

'Private Sub Command4_Click()
'txtNumPlanilla.Text = ""
'NumPlani = 0
'fraPlanillaAsociada.Visible = False
'chkExtemporaneo.Value = 0
'End Sub

Private Sub dtpInicio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      dtpFin.SetFocus
End If
End Sub
 
Private Sub dtpFin_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      txtNroCITT.SetFocus
End If
End Sub


 

Private Sub txtano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
FunctButt1.SetFocus
End If
End Sub

Private Sub TXTCITT_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Command2.SetFocus
End If

End Sub

Private Sub txtCodNaturalezaLesion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaNaturalezaLesion (1)
End If
End Sub

 

Private Sub txtCodParteLesionada_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaParteLesionada (1)
End If
End Sub

Private Sub TxtD_Importe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtD_Importe.Text) > 0 Then
       TxtDE_Numero.SelStart = 0: TxtDE_Numero.SelLength = 50: TxtDE_Numero.SetFocus
    Else
       Call SoloNumeros(TxtD_Importe, KeyAscii, True, 2)
    End If
End Sub


Private Sub TxtD_Importe_LostFocus()
    If Len(TxtD_Importe.Text) = 0 Then TxtD_Importe.Text = 0
    TxtD_Importe.Text = Format(TxtD_Importe.Text, "#,##0.00")
    
    LblTotal.Caption = Format(CDbl(LblDias.Caption) * CDbl(TxtD_Importe.Text), "#,##0.00")
    LblDE_Monto.Caption = Format(Round(LblTotal.Caption, 0), "#,##0.00")
    LblDC_ADepositar.Caption = Format(CDbl(LblDE_Monto.Caption) - CDbl(TxtDC_Depositado.Text), "#,##0.00")
End Sub


Private Sub TxtD_Observacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       CmdDatos_Guardar.SetFocus
    Else
       KeyAscii = Asc(StrConv(Chr$(KeyAscii), vbUpperCase))
    End If
End Sub

Private Sub TxtDC_Cod_Banco_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
     Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where len(Cod_Banco)>0 and Flg_Operativo = '*' and ", TxtDC_Cod_Banco, TxtDC_Des_Banco, 1, Me)
  End If
End Sub


Private Sub TxtDC_Depositado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtDC_Depositado.Text) > 0 Then
       TxtD_Observacion.SelStart = 0: TxtD_Observacion.SelLength = 50: TxtD_Observacion.SetFocus
    Else
       Call SoloNumeros(TxtDC_Depositado, KeyAscii, True, 2)
    End If
End Sub

Private Sub TxtDC_Depositado_LostFocus()
    If Len(TxtDC_Depositado.Text) = 0 Then TxtDC_Depositado.Text = 0
    TxtDC_Depositado.Text = Format(TxtDC_Depositado.Text, "#,##0.00")
    
    LblDC_ADepositar.Caption = Format(CDbl(TxtDE_Monto) - CDbl(TxtDC_Depositado.Text), "#,##0.00")
    LblDC_ADepositar.Caption = Format(CDbl(LblDE_Monto.Caption) - CDbl(TxtDC_Depositado.Text), "#,##0.00")

End Sub


Private Sub TxtDC_Des_Banco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where len(Cod_Banco)>0 and Flg_Operativo = '*' and ", TxtDC_Cod_Banco, TxtDC_Des_Banco, 2, Me)
    End If
End Sub


Private Sub TxtDE_Monto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtDE_Monto.Text) > 0 Then
       TxtDC_Cod_Banco.SelStart = 0: TxtDC_Cod_Banco.SelLength = 50: TxtDC_Cod_Banco.SetFocus
    Else
       Call SoloNumeros(TxtDE_Monto, KeyAscii, True, 2)
    End If
End Sub


Private Sub TxtDE_Monto_LostFocus()
    If Len(TxtDE_Monto.Text) = 0 Then TxtDE_Monto.Text = 0
    TxtDE_Monto.Text = Format(TxtDE_Monto.Text, "#,##0.00")
    
    LblDC_ADepositar.Caption = Format(CDbl(TxtDE_Monto) - CDbl(TxtDC_Depositado.Text), "#,##0.00")
    
End Sub


Private Sub TxtDE_Numero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(TxtDE_Numero) > 0 Then
       DptDE_Fecha.SetFocus
    Else
       KeyAscii = Asc(StrConv(Chr$(KeyAscii), vbUpperCase))
    End If
End Sub


Private Sub txtDesNaturalezaLesion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaNaturalezaLesion (2)
End If
End Sub
Private Sub BuscaNaturalezaLesion(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset

     
    strSQL = "Select Cod_Naturaleza_Lesion as Código, Des_Naturaleza_Lesion as Descripción From RH_Naturaleza_Lesion WHERE  "
    txtCodNaturalezaLesion = Trim(txtCodNaturalezaLesion)
    txtDesNaturalezaLesion = Trim(txtDesNaturalezaLesion)
    sField = txtCodFamilia
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Naturaleza_Lesion like '%" & txtCodNaturalezaLesion & "%'"
    Case 2: strSQL = strSQL & "Des_Naturaleza_Lesion like '%" & txtDesNaturalezaLesion & "%'"
    End Select
    
    txtCodNaturalezaLesion = ""
    txtDesNaturalezaLesion = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = " Seleccione - Naturaleza de la Lesión"
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("Código").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Descripción").Index)
        End If
        
        If codigo <> "" Then
            txtCodNaturalezaLesion = RTrim(codigo)
            txtDesNaturalezaLesion = RTrim(Descripcion)
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub BuscaParteLesionada(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset

'3   Cod_Parte_Lesionada char    2   0
'0   Des_Parte_Lesionada varchar 255 0
     
    strSQL = "Select Cod_Parte_Lesionada as Código, Des_Parte_Lesionada as Descripción From RH_ParteLesionada WHERE  "
    txtCodParteLesionada = Trim(txtCodParteLesionada)
    txtDesParteLesionada = Trim(txtDesParteLesionada)
    sField = txtCodFamilia
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Parte_Lesionada like '%" & txtCodParteLesionada & "%'"
    Case 2: strSQL = strSQL & "Des_Parte_Lesionada like '%" & txtDesParteLesionada & "%'"
    End Select
    
    txtCodParteLesionada = ""
    txtDesParteLesionada = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = " Seleccione - Parte de la Lesión"
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("Código").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Descripción").Index)
        End If
        
        If codigo <> "" Then
            txtCodParteLesionada = RTrim(codigo)
            txtDesParteLesionada = RTrim(Descripcion)
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub



Private Sub txtDesParteLesionada_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaParteLesionada (2)
End If
End Sub

Private Sub txtNroCITT_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      txtObservaciones.SetFocus
End If
End Sub

Private Sub txtNumPlanilla_KeyPress(KeyAscii As Integer)
 
If KeyAscii = 13 Then

Dim Valor  As String
If Txtcod_Fabrica.Text = "001" Then
    Valor = DevuelveCampo(" select cod_tipo_planilla1 from rh_Tipo_Subsidio where Tip_Subsidio= '" & Left(Cbo_Tipo, 2) & "' ", cCONNECT)
End If
     
If Txtcod_Fabrica.Text = "002" Then
    Valor = DevuelveCampo(" select cod_tipo_planilla2 from rh_Tipo_Subsidio where Tip_Subsidio= '" & Left(Cbo_Tipo, 2) & "' ", cCONNECT)
End If

     BUSCAPLANILLA (Valor)
     'NumPlani = txtNumPlanilla
     'fraPlanillaAsociada.Visible = False
     cmdAceptar.SetFocus


End If
End Sub


Private Sub BUSCAPLANILLA(Valor As String)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " Exec rh_muestra_descripcion_planilla_subsidios  '" & Txtcod_Fabrica.Text & "' ,'" & Txt_Tipo.Text & "', '" & Valor & "'"
    txtNumPlanilla = Trim(txtNumPlanilla)
    txtDesPlanilla = Trim(txtDesPlanilla)
    sField = txtNumPlanilla
    
    
    
    txtNumPlanilla = ""
    txtDesPlanilla = ""
    With frmBusqGeneral3
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar - Planilla"
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .gexLista.RowCount
        Set rstAux = .gexLista.ADORecordset
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexLista.RowCount = 1 Then
            codigo = .gexLista.Value(.gexLista.Columns("Correlativo_Planilla").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripcion").Index)
        End If
        
        If codigo <> "" Then
            txtNumPlanilla = RTrim(codigo)
            txtDesPlanilla = RTrim(Descripcion)
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
     ' Command1.SetFocus
      dtpFechaRecepcion.SetFocus
End If
End Sub

Private Sub cmdAceptar_Click()

On Error GoTo hand

Dim flag_extemporaneo As String
Dim flag_continuado As String
Dim f_continuado As Date

If chkContinuado.Value = 0 Then
    flag_continuado = "N"


Else
    flag_continuado = "S"

End If

If chkExtemporaneo.Value = 0 Then
            NumPlani = 0
            flag_extemporaneo = "N"
Else

    If txtNumPlanilla.Text <> "" Then
        NumPlani = Trim(txtNumPlanilla.Text)
        flag_extemporaneo = "S"
    Else
        MsgBox ("Ingrese el numero de planilla asociada")
    Exit Sub
    End If
End If

Dim valorRTPS  As String
valorRTPS = DevuelveCampo(" select cod_RTPS from RH_Tipo_subsidio where tip_Subsidio='" & Left(Cbo_Tipo, 2) & "' ", cCONNECT)

 
If valorRTPS = "51" Or valorRTPS = "52" Or valorRTPS = "53" Or valorRTPS = "54" Then

    If txtNroCITT.Text = "" Then
     MsgBox "Es obligatorio el ingreso del Nro CITT", vbInformation
     txtNroCITT.SetFocus
     Exit Sub
    End If

End If

'==> CONCEPTO DE ASISTENCIA QUE TIENE EL SUBSIDIO
    strSQL = " SELECT  TOP 1 Cod_concepAsist  FROM   AS_Conceptos WHERE Tip_Subsidio = '" & Left(Cbo_Tipo, 2) & "'  AND Cod_Fabrica = '" & Txtcod_Fabrica & "'"
    
    txtCodConcepAsis = DevuelveCampo(strSQL, cCONNECT)
    'TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica

 
 If valorRTPS = "53" Then
    If txtCodParteLesionada.Text = "" Then
    MsgBox "Ingrese la parte lesionada", vbInformation
     txtCodParteLesionada.SetFocus
     Exit Sub
    End If
    
    If txtCodNaturalezaLesion.Text = "" Then
    MsgBox "Ingrese la naturaleza de la lesión", vbInformation
    txtCodNaturalezaLesion.SetFocus
    Exit Sub
     
    End If
    
 End If
 
If Accion = "U" Then
    If MsgBox("Esta seguro de actualizar los datos", vbInformation + vbYesNo, "AVISO") = vbYes Then
        strSQL = "EXEC RH_MAN_SUBSIDIO  '" & Accion & "','" & Txtcod_Fabrica & "','" & TxtTip_Trabajador2 & "','" & TxtCod_Trabajador2 & _
         "','" & GridEX1.Value(GridEX1.Columns("Sec_Subsidio").Index) & "','" & Left(Cbo_Tipo, 2) & "','" & dtpInicio.Value & _
         "','" & dtpFin.Value & "','" & txtNroCITT.Text & "','" & txtObservaciones & "','" & flag_extemporaneo & "','" & Left(txtCodConcepAsis.Text, 4) & "','" & _
          dtpFechaRecepcion.Value & "'," & NumPlani & ",'" & Trim(txtCodParteLesionada.Text) & "','" & Trim(txtCodNaturalezaLesion.Text) & "','" & _
          flag_continuado & "','" & DTPicker1.Value & "','" & vusu & "','" & Trim(Tip_Atencion) & "','" & Trim(Tip_Transmitido) & "'"
          'CDate(Format(Me.dt_fec_inicia_ges.Value, "dd-mm-yyyy")) & "','" & _
          'CDate(Format(Me.dt_fec_fin_ges.Value, "dd-mm-yyyy")) & "'"

        Call ExecuteSQL(cCONNECT, strSQL)
        fraIngreso.Visible = False
        mostrar
    End If
Else
    strSQL = "EXEC RH_MAN_SUBSIDIO  '" & Accion & "','" & Txtcod_Fabrica & "','" & TxtTip_Trabajador2 & "','" & TxtCod_Trabajador2 & _
         "','" & GridEX1.Value(GridEX1.Columns("Sec_Subsidio").Index) & "','" & Left(Cbo_Tipo, 2) & "','" & dtpInicio.Value & _
         "','" & dtpFin.Value & "','" & txtNroCITT.Text & "','" & txtObservaciones & "','" & flag_extemporaneo & "','" & _
         Left(txtCodConcepAsis.Text, 4) & "','" & dtpFechaRecepcion.Value & "'," & NumPlani & ",'" & Trim(txtCodParteLesionada.Text) & "','" & _
         Trim(txtCodNaturalezaLesion.Text) & "','" & flag_continuado & "','" & DTPicker1.Value & "','" & vusu & "','" & Trim(Tip_Atencion) & "','" & Trim(Tip_Transmitido) & "'"
         'CDate(Format(Me.dt_fec_inicia_ges.Value, "dd-mm-yyyy")) & "','" & _
         'CDate(Format(Me.dt_fec_fin_ges.Value, "dd-mm-yyyy")) & "'"
         
    Call ExecuteSQL(cCONNECT, strSQL)
    fraIngreso.Visible = False
    mostrar
End If




Exit Sub
hand:
    ErrorHandler err, "Subsidios"

End Sub

Private Sub cmdCancelar_Click()
fraIngreso.Visible = False
End Sub

Private Sub Form_Load()

FrmDatosAdicionales.Width = 7740
FrmDatosAdicionales.Height = 5010
FrmDatosAdicionales.Left = (Me.Width / 2) - (FrmDatosAdicionales.Width / 2)
FrmDatosAdicionales.Top = 1420

txtano.Text = Year(Date)
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt2.FunctionsUser = sSeguridad
sOpcion = "1"
buscarPor = "1"
TReporte = Option1.Caption
NumPlani = 0
dtpFechaRecepcion.Value = Date
Frame2.Visible = False


End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
mostrar
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"

If Txt_Tipo <> "" And Txtcod_Fabrica <> "" Then
fraIngreso.Visible = True
Accion = "I"
limpiar
Filltipo

 TxtCod_Trabajador2.Enabled = True
 TxtNom_Trabajador2.Enabled = True
 TxtTip_Trabajador2.Enabled = True

TxtTip_Trabajador2.Text = Txt_Tipo.Text
TxtCod_Trabajador2.SetFocus
dtpFechaRecepcion.Value = Null
dtpInicio.Value = Date
dtpFin.Value = Date
Ck_Atencion_EsSalud.Value = 1
Ck_Atencion_Privado.Value = 0
Ck_Transmitido.Value = 0
Ck_No_Transmitido = 1
Else
MsgBox ("Elija la Fabrica  y el tipo de trabajador")
End If

Case "MODIFICAR"

 If GridEX1.RowCount = 0 Then Exit Sub
 fraIngreso.Visible = True
 Accion = "U"
 limpiar2
 'Filltipo
 ObteberDatos
 TxtCod_Trabajador2.Enabled = False
 TxtNom_Trabajador2.Enabled = False
 TxtTip_Trabajador2.Enabled = False
 Cbo_Tipo.SetFocus
 
 If GridEX1.Value(GridEX1.Columns("Tip_Atencion").Index) = "E" Then
    Ck_Atencion_EsSalud.Value = 1
    Ck_Atencion_Privado.Value = 0
 ElseIf GridEX1.Value(GridEX1.Columns("Tip_Atencion").Index) = "P" Then
    Ck_Atencion_EsSalud.Value = 0
    Ck_Atencion_Privado.Value = 1
 Else
    Ck_Atencion_EsSalud.Value = 1
    Ck_Atencion_Privado.Value = 0
 End If
 
' If GridEX1.Value(GridEX1.Columns("Tip_Atencion").Index) = "P" Then
'    Ck_Atencion_EsSalud.Value = 0
'    Ck_Atencion_Privado.Value = 1
' End If
 
 
 
  If GridEX1.Value(GridEX1.Columns("Tip_Transmitido").Index) = "S" Then
    Ck_Transmitido.Value = 1
    Ck_No_Transmitido.Value = 0
 End If
 
 If GridEX1.Value(GridEX1.Columns("Tip_Transmitido").Index) = "N" Then
    Ck_Transmitido.Value = 0
    Ck_No_Transmitido.Value = 1
 End If

Case "ELIMINAR"
  If GridEX1.RowCount = 0 Then Exit Sub
    On Error GoTo Errox
    If MsgBox("Esta seguro de eliminar el registro", vbInformation + vbYesNo, "AVISO") = vbYes Then
     strSQL = "EXEC RH_MAN_SUBSIDIO  'D','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index) & _
         "','" & GridEX1.Value(GridEX1.Columns("Sec_Subsidio").Index) & "','" & Left(Cbo_Tipo, 2) & "','" & dtpInicio.Value & _
         "','" & dtpFin.Value & "','" & txtNroCITT.Text & "','" & txtObservaciones & "','" & flag_extemporaneo & "','" & Left(txtCodConcepAsis.Text, 4) & "','" & dtpFechaRecepcion.Value & "'," & NumPlani & ""
     Call ExecuteSQL(cCONNECT, strSQL)
     mostrar
     End If
  Case "IMPRIMIR"
   If GridEX1.RowCount = 0 Then Exit Sub
   Reporte
  Case "IMPRIMIRDM"
     Dim frDm  As New frmDescansosMedicos
     frDm.Tipo = "1"
     frDm.Show 1
  Case "SUBSIDIOS"
     Dim frSub  As New frmDescansosMedicos
     frSub.Caption = "Subsidios"
     frSub.Tipo = "2"
     frSub.Show 1
     
  Case "CITT"
      If GridEX1.RowCount = 0 Then Exit Sub
        Frame3.Visible = True
        Accion = "U"
        TXTCITT.Text = ""
        TXTCITT.Text = Trim(GridEX1.Value(GridEX1.Columns("Nro_CITT").Index))
        TXTCITT.SetFocus
  Case "DATOADIC"
      If GridEX1.RowCount = 0 Then Exit Sub
      Call LimpiarDatoAdic
      TxtDE_Numero.Text = GridEX1.Value(GridEX1.Columns("Num_Expediente").Index)
      If Not IsNull(GridEX1.Value(GridEX1.Columns("Fec_Expediente").Index)) Then
         DptDE_Fecha.Value = GridEX1.Value(GridEX1.Columns("Fec_Expediente").Index)
      End If
      
      LblDE_Monto.Caption = Format(GridEX1.Value(GridEX1.Columns("Imp_Expediente").Index), "#,##0.00")
      TxtDC_Cod_Banco.Text = Trim(GridEX1.Value(GridEX1.Columns("Ban_Cobranza").Index))
      TxtDC_Des_Banco.Text = Trim(GridEX1.Value(GridEX1.Columns("Des_Cobranza").Index))

      If Not IsNull(GridEX1.Value(GridEX1.Columns("Fec_Cobranza").Index)) Then
         DptDC_Fecha.Value = GridEX1.Value(GridEX1.Columns("Fec_Cobranza").Index)
      End If
      
      TxtDC_Depositado.Text = Format(GridEX1.Value(GridEX1.Columns("Dep_Cobranza").Index), "#,##0.00")
      LblDC_ADepositar.Caption = Format(CDbl(LblDE_Monto.Caption) - CDbl(TxtDC_Depositado.Text), "#,##0.00")
      TxtD_Importe.Text = Format(GridEX1.Value(GridEX1.Columns("Sub_Diario").Index), "#,##0.00")
      TxtD_Observacion.Text = GridEX1.Value(GridEX1.Columns("Observacion").Index)
        
      LblDias.Caption = GridEX1.Value(GridEX1.Columns("Dias").Index)
      LblTotal.Caption = Format(CInt(LblDias.Caption) * CDbl(TxtD_Importe.Text), "#,##0.00")
      
      LblTitulo(0).Caption = "COD : " & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) + "-" + GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) + " " + GridEX1.Value(GridEX1.Columns("NOM_TRABAJADOR").Index)
      LblTitulo(1).Caption = "SEC  : " & CStr(GridEX1.Value(GridEX1.Columns("Sec_Subsidio").Index)) + "-" + UCase(GridEX1.Value(GridEX1.Columns("DES_SUBSIDIO").Index)) + " " + Format(GridEX1.Value(GridEX1.Columns("Fec_Inicio_Subsidio").Index), "dd/mm/yy") + "-" + Format(GridEX1.Value(GridEX1.Columns("Fec_Fin_Subsidio").Index), "dd/mm/yy")
                
      Call Habilitar(False)
      FrmDatosAdicionales.Visible = True
      TxtD_Importe.SelStart = 0: TxtD_Importe.SelLength = 50: TxtD_Importe.SetFocus
        
  Case "SALIR"
 
   Unload Me
End Select
Exit Sub
Errox:
        ErrorHandler err, "Error al Eliminar"
End Sub


Private Sub Option1_Click()
 
sOpcion = "1"
buscarPor = "1"
TReporte = Option1.Caption
TxtTip_Trabajador = ""
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
txtano.Visible = True
lblano.Visible = True
txtano.Text = Year(Date)
Txt_Tipo.SetFocus
 
End Sub

Private Sub Option2_Click()
sOpcion = "2"
buscarPor = "2"
TReporte = Option2.Caption
txtano.Visible = True
lblano.Visible = True
txtano.Text = Year(Date)
TxtTip_Trabajador.SetFocus
End Sub

Private Sub Option3_Click()
sOpcion = "3"
buscarPor = "3"
TReporte = Option3.Caption
txtano.Visible = False
lblano.Visible = False
txtano.Text = ""
Txt_Centro.SetFocus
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
        
    End If

End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
         Txt_Tipo.SetFocus
    End If
End If

End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    FunctButt1.SetFocus
End If

End Sub

Private Sub TxtCod_Trabajador2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR2(2)
   Cbo_Tipo.SetFocus
End If

End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        FunctButt1.SetFocus
    End If
End Sub

Private Sub TxtNom_Trabajador2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR2(3)
        Cbo_Tipo.SetFocus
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
    TxtCod_Trabajador.SetFocus
End If
    
   
 
End Sub

Private Sub BuscaConceptoAsistencia()
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT  Cod_concepAsist,Des_concepAsist FROM   AS_Conceptos WHERE "
    
    txtCodConcepAsis = Trim(txtCodConcepAsis)
    'TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
   
    strSQL = strSQL & " Tip_Subsidio = '" & Left(Cbo_Tipo, 2) & "'  AND Cod_Fabrica = '" & Txtcod_Fabrica & "'"
    
    
    txtCodConcepAsis = ""
    'TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodConcepAsis = rstAux!cod_concepAsist & " ----> " & rstAux!Des_concepAsist
            'TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                txtCodConcepAsis.Enabled = False
                'TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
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
Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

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
Set rs = Nothing
End Sub

Sub BUSCATRABAJADOR2(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador2.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador2.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador2.Text & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador2.Text) & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "' and tip_trabajador like '%" & TxtTip_Trabajador2.Text & "%'"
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
    TxtTip_Trabajador2.Text = codigo
    TxtCod_Trabajador2.Text = Descripcion
    TxtNom_Trabajador2.Text = TipoAdd
    
    codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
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
                    Set rs = Nothing
                    If sOpcion = 1 Then FunctButt1.SetFocus
                    If sOpcion = 2 Then TxtTip_Trabajador.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Public Sub BUSCA_TIPTRABAJADOR2(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Tip_Planilla as 'Código' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.TxtTip_Trabajador2.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.TxtTip_Trabajador2.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.TxtTip_Trabajador2 = Trim(codigo)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    TxtCod_Trabajador2.SetFocus
    End Select
    codigo = ""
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
                    Me.TxtTip_Trabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.TxtTip_Trabajador = UCase(Trim(codigo))
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                     
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub




Public Sub BuscaCosto(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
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


 

Private Sub TxtTip_Trabajador2_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then
  '  TxtTip_Trabajador2 = UCase(TxtTip_Trabajador2)
  '  TxtCod_Trabajador2.SetFocus
'End If


If KeyAscii = 13 Then
        If Trim(Me.TxtTip_Trabajador2.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR2(2)
            TxtCod_Trabajador2.SetFocus
        Else
            Call Me.BUSCA_TIPTRABAJADOR2(1)
            TxtCod_Trabajador2.SetFocus
        End If
   
End If


End Sub


Private Sub Filltipo()
On Error GoTo Fin

    strSQL = "SELECT Tip_subsidio,des_subsidio FROM RH_Tipo_Subsidio"
    
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    Cbo_Tipo.Clear
    Do Until .EOF
        Cbo_Tipo.AddItem !Tip_Subsidio & " " & !DES_SUBSIDIO
        .MoveNext
    Loop
    End With
    If Cbo_Tipo.ListCount > 0 Then Cbo_Tipo.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Tipos"
End Sub

Private Sub Filltipo2(ByVal tip_sub As String)
On Error GoTo Fin

    strSQL = "exec RH_CG_SUBSIDIO '" & tip_sub & "' "
    
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    Cbo_Tipo.Clear
    Do Until .EOF
        Cbo_Tipo.AddItem !Tip_Subsidio & " " & !DES_SUBSIDIO
        .MoveNext
    Loop
    End With
    If Cbo_Tipo.ListCount > 0 Then Cbo_Tipo.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Tipos"
End Sub


Private Sub limpiar()

 txtNroCITT.Text = ""
 TxtTip_Trabajador2.Text = ""
 TxtCod_Trabajador2.Text = ""
 TxtNom_Trabajador2.Text = ""
 txtObservaciones.Text = ""
 txtSecSub.Text = ""
 txtNumPlanilla.Text = ""
 txtCodConcepAsis.Text = ""
 chkExtemporaneo.Value = 0
 txtCodParteLesionada.Text = ""
  txtDesParteLesionada.Text = ""
 txtCodNaturalezaLesion.Text = ""
 txtDesNaturalezaLesion.Text = ""
 chkContinuado.Value = 0
End Sub

Private Sub limpiar2()
 txtSecSub.Text = ""
 TxtTip_Trabajador2.Text = ""
 TxtCod_Trabajador2.Text = ""
 TxtNom_Trabajador2.Text = ""
 txtNroCITT.Text = ""
 txtObservaciones.Text = ""
 txtNumPlanilla.Text = ""
 txtCodConcepAsis.Text = ""
 chkExtemporaneo.Value = 0
 txtCodParteLesionada.Text = ""
  txtDesParteLesionada.Text = ""
 txtCodNaturalezaLesion.Text = ""
 txtDesNaturalezaLesion.Text = ""
chkContinuado.Value = 0
 
 
End Sub

Sub mostrar()

On Error GoTo Fin

strSQL = " exec RH_MUESTRA_SUBSIDIOS '" & buscarPor & "','" & Txtcod_Fabrica.Text & "','" & Txt_Tipo.Text & "','" & TxtCod_Trabajador.Text & "','" & Txt_Centro.Text & "','" & vusu & "','" & txtano.Text & "'"

Set GridEX1.ADORecordset = Nothing
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.SetFocus


    

 GridEX1.Columns("Cod_Fabrica").Width = 400
 GridEX1.Columns("tip_trabajador").Width = 400
 GridEX1.Columns("cod_trabajador").Width = 400

      
GridEX1.Columns("cod_trabajador").Width = 650
GridEX1.Columns("cod_trabajador").Caption = "Codigo"
'GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

 GridEX1.Columns("NOM_TRABAJADOR").Width = 3000
 GridEX1.Columns("NOM_TRABAJADOR").Caption = "Apellidos y Nombres"
'GridEX1.Columns("NOM_TRABAJADOR").HeaderAlignment = jgexAlignCenter


 GridEX1.Columns("FLG_SUBSIDIO_CONTINUADO").Width = 0



 GridEX1.Columns("Sec_Subsidio").Width = 500
 GridEX1.Columns("Sec_Subsidio").Caption = "Secuencia"
'GridEX1.Columns("Sec_Subsidio").HeaderAlignment = jgexAlignCenter


 GridEX1.Columns("Tip_Subsidio").Width = 500
 GridEX1.Columns("Tip_Subsidio").Caption = "Tipo Subsidio"
'GridEX1.Columns("Tip_Subsidio").HeaderAlignment = jgexAlignCenter

 GridEX1.Columns("DES_SUBSIDIO").Width = 2500
 GridEX1.Columns("DES_SUBSIDIO").Caption = "Des Subsidio"
'GridEX1.Columns("DES_SUBSIDIO").HeaderAlignment = jgexAlignCenter


 GridEX1.Columns("Fec_Inicio_Subsidio").Width = 1100
 GridEX1.Columns("Fec_Inicio_Subsidio").Caption = "Fecha Inicio"
'GridEX1.Columns("Fec_Inicio_Subsidio").HeaderAlignment = jgexAlignCenter


 GridEX1.Columns("Fec_Fin_Subsidio").Width = 1100
 GridEX1.Columns("Fec_Fin_Subsidio").Caption = "Fecha Fin"
'GridEX1.Columns("Fec_Fin_Subsidio").HeaderAlignment = jgexAlignCenter


 GridEX1.Columns("DIAS").Width = 500
 GridEX1.Columns("DIAS").Caption = "Dias"
 GridEX1.Columns("DIAS").TextAlignment = jgexAlignCenter
 
 GridEX1.Columns("Nro_CITT").Width = 1200
 GridEX1.Columns("Nro_CITT").Caption = "Nro CITT"
'GridEX1.Columns("Nro_CITT").HeaderAlignment = jgexAlignCenter


 GridEX1.Columns("Observaciones").Width = 2000
 GridEX1.Columns("Observaciones").Caption = "Observaciones"
'GridEX1.Columns("Observaciones").HeaderAlignment = jgexAlignCenter

 GridEX1.Columns("COD_CENCOST").Width = 700
 GridEX1.Columns("COD_CENCOST").Caption = "Cod Centro Costo"
'GridEX1.Columns("COD_CENCOST").HeaderAlignment = jgexAlignCenter

 GridEX1.Columns("DES_CENCOST").Width = 2000
 GridEX1.Columns("DES_CENCOST").Caption = "Centro de Costo"
  
 
'GridEX1.Columns("DES_CENCOST").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Flg_extemporaneo").Visible = False
GridEX1.Columns("Cod_ConcepAsist").Visible = False
GridEX1.Columns("Fec_Recepcion_Documentos").Visible = False
GridEX1.Columns("Num_Corre_Planilla_Extermporaneo").Visible = False
  
GridEX1.Columns("Tip_Atencion").Visible = False
GridEX1.Columns("Tip_Transmitido").Visible = False
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub ObteberDatos()


Dim codigoTraba As String
Dim tipoTraba As String
Dim codigoFabri As String
Dim SECUENCIA As String
Dim trabajador As String
Dim fecInicio As String
Dim Fecfin As String
Dim Nro As String
Dim Observaciones As String
Dim CodConcepAsis As String

 Cbo_Tipo.Clear
  Filltipo2 (Trim(GridEX1.Value(GridEX1.Columns("tip_Subsidio").Index)))
  codigoTraba = GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)
  tipoTraba = GridEX1.Value(GridEX1.Columns("Tip_trabajador").Index)
  codigoFabri = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
  SECUENCIA = GridEX1.Value(GridEX1.Columns("Sec_Subsidio").Index)
  trabajador = GridEX1.Value(GridEX1.Columns("NOM_TRABAJADOR").Index)
  fecInicio = GridEX1.Value(GridEX1.Columns("Fec_Inicio_Subsidio").Index)
  Fecfin = GridEX1.Value(GridEX1.Columns("Fec_Fin_Subsidio").Index)
  Nro = GridEX1.Value(GridEX1.Columns("Nro_CITT").Index)
  Observaciones = GridEX1.Value(GridEX1.Columns("Observaciones").Index)
  CodConcepAsis = GridEX1.Value(GridEX1.Columns("Cod_ConcepAsist").Index)
  
  Cbo_Tipo.Text = GridEX1.Value(GridEX1.Columns("tip_Subsidio").Index) & " " & GridEX1.Value(GridEX1.Columns("DES_SUBSIDIO").Index)
  
  
    TxtTip_Trabajador2.Text = tipoTraba
    TxtCod_Trabajador2.Text = codigoTraba
    TxtNom_Trabajador2.Text = trabajador
    txtSecSub.Text = SECUENCIA
    dtpInicio.Value = fecInicio
    dtpFin.Value = Fecfin
    txtNroCITT.Text = Trim(Nro)
    txtObservaciones.Text = Trim(Observaciones)
    txtCodConcepAsis.Text = Trim(CodConcepAsis)
    
    If GridEX1.Value(GridEX1.Columns("Flg_extemporaneo").Index) = "S" Then
    chkExtemporaneo.Value = 1
    Else
    chkExtemporaneo.Value = 0
    End If
    
    If GridEX1.Value(GridEX1.Columns("FLG_SUBSIDIO_CONTINUADO").Index) = "S" Then
    chkContinuado.Value = 1
    Frame2.Visible = True
       ' If IsNull(GridEX1.Value(GridEX1.Columns("Fec_Inicio_Subsidio_Continuado").Index)) Then
        '    DTPicker1.Value = Date
        'Else
            DTPicker1.Value = GridEX1.Value(GridEX1.Columns("Fec_Inicio_Subsidio_Continuado").Index)
        'End If
    Else
    chkContinuado.Value = 0
    Frame2.Visible = False
    End If
    
    dtpFechaRecepcion.Value = GridEX1.Value(GridEX1.Columns("Fec_Recepcion_Documentos").Index) 'Fec_Recepcion_Documentos
    
    If dtpFechaRecepcion.Value = "01/01/1900" Then
    
    dtpFechaRecepcion.Value = Date
    dtpFechaRecepcion.Value = Null
     
    End If
    
    txtNumPlanilla.Text = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla_Extermporaneo").Index)
    txtCodConcepAsis.Text = CodConcepAsis & "--->" & DevuelveCampo("SELECT  Des_concepAsist FROM   AS_Conceptos WHERE   cod_concepAsist = '" & Trim(CodConcepAsis) & "' AND Cod_Fabrica = '" & Txtcod_Fabrica & "'", cCONNECT)
    txtDesPlanilla.Text = DevuelveCampo(" select dbo.RH_Descripcion_Planilla ('" & Trim(Txtcod_Fabrica.Text) & "' ,'" & Trim(Txt_Tipo.Text) & "' ,'" & Trim(GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla_Extermporaneo").Index)) & "')", cCONNECT)
    txtCodParteLesionada.Text = Trim(GridEX1.Value(GridEX1.Columns("Cod_Parte_Lesionada").Index))
    txtCodNaturalezaLesion.Text = Trim(GridEX1.Value(GridEX1.Columns("Cod_Naturaleza_Lesion").Index))
    
    If txtCodParteLesionada <> "" Then
    BuscaParteLesionada (1)
    End If
    
    If txtCodNaturalezaLesion <> "" Then
    BuscaNaturalezaLesion (1)
    End If
   
   ' BuscaConceptoAsistencia

End Sub


Sub Reporte()
Dim strSQL As String
Dim sMaquina As String
Dim sMaterial As String
On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String
Ruta = ""

Ruta = vRuta & "\RptListadoSubsidios.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", GridEX1.ADORecordset, TReporte
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub



