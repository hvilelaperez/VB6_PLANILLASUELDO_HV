VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Show_IngConceptos_Bono 
   Caption         =   "Ingreso de Conceptos"
   ClientHeight    =   9300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   ScaleHeight     =   9300
   ScaleWidth      =   12615
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FrameVacaciones 
      Caption         =   "Formato de vacaciones"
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
      Height          =   1785
      Left            =   4350
      TabIndex        =   71
      Top             =   5070
      Visible         =   0   'False
      Width           =   4185
      Begin VB.OptionButton OptImprimir 
         Caption         =   "Imprimir"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2520
         TabIndex        =   75
         Top             =   480
         Width           =   1125
      End
      Begin VB.OptionButton OptVisualizarVacaciones 
         Caption         =   "Visualizar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   870
         TabIndex        =   74
         Top             =   510
         Value           =   -1  'True
         Width           =   1485
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   2130
         TabIndex        =   73
         Top             =   960
         Width           =   1155
      End
      Begin VB.CommandButton cmdAceptar 
         Caption         =   "&Aceptar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   990
         TabIndex        =   72
         Top             =   960
         Width           =   1155
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt5 
      Height          =   630
      Left            =   720
      TabIndex        =   34
      Top             =   9720
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   1111
      Custom          =   "0~0~CARGAINCFIJO~Verdadero~Verdadero~&Carga Incentivos Fijos~0~0~1~~0~Falso~Falso~&Carga Incentivos Fijos~"
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1350
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin VB.TextBox Txt_Monto 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   10250
         SubFormatType   =   1
      EndProperty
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
      Height          =   360
      Left            =   11160
      TabIndex        =   20
      Top             =   8640
      Width           =   1335
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   120
      TabIndex        =   9
      Top             =   8640
      Visible         =   0   'False
      Width           =   9915
      _ExtentX        =   17489
      _ExtentY        =   1111
      Custom          =   $"Frm_Show_IngConceptos_Bono.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1350
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin VB.Frame Frame1 
      Height          =   8595
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12615
      Begin VB.CheckBox chkTodas 
         Caption         =   "Selecionar Todas"
         Height          =   315
         Left            =   10560
         TabIndex        =   70
         Top             =   2400
         Width           =   1785
      End
      Begin VB.Frame frm_Grabar 
         Enabled         =   0   'False
         Height          =   1335
         Left            =   120
         TabIndex        =   35
         Top             =   1080
         Width           =   12375
         Begin VB.Frame Fra_Vacaciones 
            Caption         =   "Vacaciones"
            Height          =   735
            Left            =   120
            TabIndex        =   65
            Top             =   480
            Width           =   5535
            Begin VB.TextBox Txt_Dias 
               Enabled         =   0   'False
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
               Height          =   285
               Left            =   3840
               TabIndex        =   66
               Top             =   360
               Width           =   615
            End
            Begin MSComCtl2.DTPicker DTPicker1 
               Height          =   285
               Left            =   960
               TabIndex        =   37
               Top             =   360
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   503
               _Version        =   393216
               Format          =   109838337
               CurrentDate     =   40634
            End
            Begin MSComCtl2.DTPicker DTPicker2 
               Height          =   285
               Left            =   2400
               TabIndex        =   38
               Top             =   360
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   503
               _Version        =   393216
               Format          =   109838337
               CurrentDate     =   40634
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   "Dias"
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
               Height          =   195
               Left            =   3960
               TabIndex        =   69
               Top             =   120
               Width           =   390
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               Caption         =   "Desde"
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
               Height          =   195
               Left            =   1440
               TabIndex        =   68
               Top             =   120
               Width           =   555
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               Caption         =   "Hasta"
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
               Height          =   195
               Left            =   2640
               TabIndex        =   67
               Top             =   120
               Width           =   510
            End
         End
         Begin VB.TextBox txtGlosa 
            Height          =   285
            Left            =   6360
            TabIndex        =   39
            Top             =   720
            Width           =   4815
         End
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1320
            MaxLength       =   1
            TabIndex        =   44
            Top             =   220
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1755
            MaxLength       =   4
            TabIndex        =   43
            Top             =   220
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2595
            TabIndex        =   42
            Top             =   220
            Width           =   2985
         End
         Begin VB.CommandButton Cmd_Grabar 
            Caption         =   "Adicionar"
            Height          =   375
            Left            =   11160
            TabIndex        =   41
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox Txt_Tareo 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   6360
            TabIndex        =   40
            Text            =   "0"
            Top             =   220
            Width           =   735
         End
         Begin VB.TextBox Txt_Periodo 
            Height          =   285
            Left            =   8160
            MaxLength       =   4
            TabIndex        =   36
            Top             =   225
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Glosa :"
            Height          =   195
            Left            =   5760
            TabIndex        =   64
            Top             =   735
            Width           =   495
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   120
            TabIndex        =   47
            Top             =   220
            Width           =   810
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Importe"
            Height          =   195
            Left            =   5760
            TabIndex        =   46
            Top             =   225
            Width           =   525
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Periodo"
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
            Left            =   7200
            TabIndex        =   45
            Top             =   225
            Visible         =   0   'False
            Width           =   660
         End
      End
      Begin VB.Frame Frame3 
         Height          =   5805
         Left            =   120
         TabIndex        =   7
         Top             =   2640
         Width           =   12375
         Begin VB.Frame frm_Periodo_Vacacional 
            Caption         =   "Periodo Vacacional"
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
            Height          =   3015
            Left            =   6840
            TabIndex        =   48
            Top             =   1200
            Visible         =   0   'False
            Width           =   3855
            Begin FunctionsButtons.FunctButt FunctButt6 
               Height          =   420
               Left            =   720
               TabIndex        =   63
               Top             =   2400
               Width           =   2460
               _ExtentX        =   4339
               _ExtentY        =   741
               Custom          =   $"Frm_Show_IngConceptos_Bono.frx":0247
               Orientacion     =   0
               Style           =   0
               Language        =   0
               TypeImageList   =   0
               ControlWidth    =   1155
               ControlHeigth   =   400
               ControlSeparator=   110
            End
            Begin VB.TextBox txt_apagar 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2280
               TabIndex        =   61
               Text            =   "0.00"
               Top             =   1920
               Width           =   1215
            End
            Begin VB.TextBox txt_diasapagar 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2280
               TabIndex        =   62
               Text            =   "0"
               Top             =   1680
               Width           =   1215
            End
            Begin VB.TextBox txt_diasppagar 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2280
               TabIndex        =   57
               Text            =   "0"
               Top             =   1200
               Width           =   1215
            End
            Begin VB.TextBox txt_porpagar 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2280
               TabIndex        =   58
               Text            =   "0.00"
               Top             =   960
               Width           =   1215
            End
            Begin VB.TextBox txt_pagado 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2280
               TabIndex        =   56
               Text            =   "0.00"
               Top             =   720
               Width           =   1215
            End
            Begin VB.TextBox txt_diaspag 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2280
               TabIndex        =   55
               Text            =   "0"
               Top             =   480
               Width           =   1215
            End
            Begin VB.TextBox txt_imptot 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2280
               TabIndex        =   54
               Text            =   "0.00"
               Top             =   240
               Width           =   1215
            End
            Begin VB.Label Label22 
               Caption         =   "Importe a Pagar:"
               Height          =   255
               Left            =   360
               TabIndex        =   60
               Top             =   1920
               Width           =   1815
            End
            Begin VB.Label Label21 
               Caption         =   "Días a Pagar:"
               Height          =   255
               Left            =   360
               TabIndex        =   59
               Top             =   1680
               Width           =   1815
            End
            Begin VB.Line Line1 
               X1              =   120
               X2              =   3600
               Y1              =   1560
               Y2              =   1560
            End
            Begin VB.Label Label20 
               Caption         =   "Días Por Pagar:"
               Height          =   255
               Left            =   360
               TabIndex        =   53
               Top             =   1200
               Width           =   1815
            End
            Begin VB.Label Label19 
               Caption         =   "Importe Por Pagar:"
               Height          =   255
               Left            =   360
               TabIndex        =   52
               Top             =   960
               Width           =   1815
            End
            Begin VB.Label Label18 
               Caption         =   "Importe Pagado:"
               Height          =   255
               Left            =   360
               TabIndex        =   51
               Top             =   720
               Width           =   1455
            End
            Begin VB.Label Label17 
               Caption         =   "Días Pagados:"
               Height          =   255
               Left            =   360
               TabIndex        =   50
               Top             =   480
               Width           =   1575
            End
            Begin VB.Label Label16 
               Caption         =   "Importe Total:"
               Height          =   255
               Left            =   360
               TabIndex        =   49
               Top             =   240
               Width           =   1575
            End
         End
         Begin VB.Frame Fra_Ingreso_Conceptos 
            Caption         =   "Adicionar Conceptos"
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
            Height          =   2535
            Left            =   2040
            TabIndex        =   12
            Top             =   3120
            Visible         =   0   'False
            Width           =   7335
            Begin VB.TextBox txtGlosam 
               Height          =   285
               Left            =   1320
               TabIndex        =   25
               Top             =   1440
               Width           =   5895
            End
            Begin VB.TextBox Txt_Periodo1 
               Height          =   285
               Left            =   1920
               MaxLength       =   4
               TabIndex        =   22
               Top             =   1080
               Visible         =   0   'False
               Width           =   615
            End
            Begin VB.TextBox Txt_Importe 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1920
               TabIndex        =   15
               Text            =   "0"
               Top             =   720
               Width           =   1095
            End
            Begin VB.TextBox Txt_Codigo 
               Height          =   285
               Left            =   1920
               MaxLength       =   4
               TabIndex        =   14
               Top             =   360
               Width           =   1095
            End
            Begin FunctionsButtons.FunctButt FunctButt3 
               Height          =   510
               Left            =   2400
               TabIndex        =   17
               Top             =   1920
               Width           =   2460
               _ExtentX        =   4339
               _ExtentY        =   900
               Custom          =   $"Frm_Show_IngConceptos_Bono.frx":02DD
               Orientacion     =   0
               Style           =   0
               Language        =   0
               TypeImageList   =   0
               ControlWidth    =   1155
               ControlHeigth   =   490
               ControlSeparator=   110
            End
            Begin VB.Label Label13 
               Caption         =   "Glosa :"
               Height          =   255
               Left            =   240
               TabIndex        =   24
               Top             =   1440
               Width           =   735
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Periodo    :"
               Height          =   195
               Left            =   240
               TabIndex        =   23
               Top             =   1080
               Visible         =   0   'False
               Width           =   765
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Importe   :"
               Height          =   195
               Left            =   240
               TabIndex        =   16
               Top             =   720
               Width           =   705
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "Codigo Trabajador  :"
               Height          =   195
               Left            =   240
               TabIndex        =   13
               Top             =   360
               Width           =   1440
            End
         End
         Begin VB.Frame FraCME 
            Caption         =   "Concepto de carga masiva desde excel"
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
            Height          =   1785
            Left            =   2280
            TabIndex        =   26
            Top             =   1320
            Visible         =   0   'False
            Width           =   4185
            Begin FunctionsButtons.FunctButt FunctButt4 
               Height          =   510
               Left            =   1170
               TabIndex        =   33
               Top             =   1110
               Width           =   2460
               _ExtentX        =   4339
               _ExtentY        =   900
               Custom          =   $"Frm_Show_IngConceptos_Bono.frx":0370
               Orientacion     =   0
               Style           =   1
               Language        =   1
               TypeImageList   =   0
               ControlWidth    =   1155
               ControlHeigth   =   490
               ControlSeparator=   110
            End
            Begin VB.TextBox Txt_DesconceptoCME 
               Height          =   300
               Left            =   1920
               TabIndex        =   30
               Top             =   690
               Width           =   2175
            End
            Begin VB.TextBox Txt_ConceptoCME 
               Height          =   300
               Left            =   1440
               TabIndex        =   29
               Top             =   690
               Width           =   495
            End
            Begin VB.TextBox Txt_Des_TipoCME 
               Height          =   300
               Left            =   1920
               TabIndex        =   28
               Top             =   330
               Width           =   2175
            End
            Begin VB.TextBox Txt_Tipo_ConceptoCME 
               Height          =   300
               Left            =   1440
               TabIndex        =   27
               Top             =   330
               Width           =   495
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "Concepto :"
               Height          =   195
               Left            =   120
               TabIndex        =   32
               Top             =   743
               Width           =   780
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               Caption         =   "Tipo Concepto :"
               Height          =   195
               Left            =   120
               TabIndex        =   31
               Top             =   383
               Width           =   1140
            End
         End
         Begin GridEX20.GridEX GridEX1 
            Height          =   5775
            Left            =   120
            TabIndex        =   8
            Top             =   120
            Width           =   12135
            _ExtentX        =   21405
            _ExtentY        =   10186
            Version         =   "2.0"
            AutomaticSort   =   -1  'True
            RecordNavigator =   -1  'True
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "Frm_Show_IngConceptos_Bono.frx":0407
            Column(2)       =   "Frm_Show_IngConceptos_Bono.frx":04CF
            FormatStylesCount=   6
            FormatStyle(1)  =   "Frm_Show_IngConceptos_Bono.frx":0573
            FormatStyle(2)  =   "Frm_Show_IngConceptos_Bono.frx":06AB
            FormatStyle(3)  =   "Frm_Show_IngConceptos_Bono.frx":075B
            FormatStyle(4)  =   "Frm_Show_IngConceptos_Bono.frx":080F
            FormatStyle(5)  =   "Frm_Show_IngConceptos_Bono.frx":08E7
            FormatStyle(6)  =   "Frm_Show_IngConceptos_Bono.frx":099F
            ImageCount      =   0
            PrinterProperties=   "Frm_Show_IngConceptos_Bono.frx":0A7F
         End
      End
      Begin VB.Frame Frame2 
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
         Height          =   975
         Left            =   120
         TabIndex        =   6
         Top             =   120
         Width           =   12375
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   495
            Left            =   11040
            TabIndex        =   5
            Top             =   240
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
         Begin VB.TextBox Txt_Tipo_Concepto 
            Height          =   300
            Left            =   1320
            TabIndex        =   1
            Top             =   220
            Width           =   495
         End
         Begin VB.TextBox Txt_Des_Tipo 
            Height          =   300
            Left            =   1800
            TabIndex        =   2
            Top             =   220
            Width           =   2175
         End
         Begin VB.TextBox Txt_Concepto 
            Height          =   300
            Left            =   1320
            TabIndex        =   3
            Top             =   580
            Width           =   495
         End
         Begin VB.TextBox Txt_Desconcepto 
            Height          =   300
            Left            =   1800
            TabIndex        =   4
            Top             =   580
            Width           =   2175
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Concepto :"
            Height          =   195
            Left            =   120
            TabIndex        =   11
            Top             =   220
            Width           =   1140
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Concepto :"
            Height          =   195
            Left            =   120
            TabIndex        =   10
            Top             =   580
            Width           =   780
         End
      End
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   10320
      TabIndex        =   21
      Top             =   8640
      Width           =   675
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Total Concepto"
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
      Height          =   240
      Left            =   0
      TabIndex        =   19
      Top             =   -120
      Width           =   1605
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Total Concepto"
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
      Height          =   240
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   1605
   End
End
Attribute VB_Name = "Frm_Show_IngConceptos_Bono"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public sTipo As String
Public Saccion As String
Public Snum_corre_planilla As String
Public SANO As String
Public SMES As String
Dim strSQL As String
Public Vok As Boolean
Public scod_fabrica As String
Public SanoSemana As String
Public TipoAdd As String
Public Flg_VacPagParc As String
Public simporte_vacaciones As Double
Public strSQL1 As String
Public RsVacaciones As New ADODB.Recordset
Public modo As String


Private Sub chkTodas_Click()

If GridEX1.RowCount > 0 Then
Call selTodas
Call configuragrilla
End If

End Sub

Private Sub selTodas()
    On Error GoTo SALTO_ERROR
    
    Dim oRs As New Recordset
    Dim blSW As Boolean
    
    Me.GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    oRs.MoveFirst
    Do While Not oRs.EOF
        oRs.Fields("SEL").Value = CBool(chkTodas.Value)
        oRs.MoveNext
    Loop
    
    Set GridEX1.ADORecordset = oRs
    
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub cmdAceptar_Click()
    On Error GoTo SALTO_ERROR
        
    Dim rs As New ADODB.Recordset
    GridEX1.Update
    Set rs = GridEX1.ADORecordset
    rs.MoveFirst
    Do While Not rs.EOF
        If rs("Sel") = True Then
            Vacaciones_Excel rs("CODIGO"), rs("TRABAJADOR"), Format(rs("Ingreso"), "dd/mm/yyyy"), Format(rs("Fec_Inicio_Vacaciones"), "dd/mm/yyyy"), Format(rs("Fec_Fin_Vacaciones"), "dd/mm/yyyy"), rs("DIAS"), rs("PERIODO")
        End If
        rs.MoveNext
    Loop
    MsgBox "la Transaccion se realizo correctamente...", vbInformation, Me.Caption
    cmdCancelar_Click
Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub cmdCancelar_Click()
    FrameVacaciones.Visible = False
    Frame3.Enabled = True
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
If Saccion <> "U" Or Saccion <> "I" Then
GridEX1.col = 1
End If
End Sub


Private Function conceptosSelc() As String
 Dim sCodigo  As String
 Dim sDescripcion  As String
 
 Dim oRs As New ADODB.Recordset
    GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("SEL").Value) = True Then
                sCodigo = sCodigo + "," + Right(Trim(oRs.Fields("Codigo").Value), 4)
        End If
        oRs.MoveNext
    Loop
    conceptosSelc = sCodigo 'Right(sCodigo, Len(sCodigo) - 1)
    
End Function


'strSQL = "SELECT flg_vacaciones_pago_parciales FROM  rh_control"
'Flg_VacPagParc = DevuelveCampo(strSQL, cCONNECT)

Private Sub Cmd_Grabar_Click()

    If Flg_VacPagParc = "S" And Me.Txt_Tipo_Concepto.Text = "1" And Me.Txt_Concepto.Text = "23" Then
        If Me.Txt_Periodo.Text = "" Then MsgBox "Falta el Periodo": Me.Txt_Periodo.SetFocus: Exit Sub
        If Me.Txt_Periodo.Visible = False Then MsgBox "Seleccione Adicionar ": Me.FunctButt1.SetFocus: Exit Sub
            'Me.frm_Periodo_Vacacional.Visible = True
            
            Call Vacaciones
            Txt_Dias.Text = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
            Grabar
            TxtCod_Trabajador = ""
            TxtNom_Trabajador = ""
            'Call Calcular_Vacaciones(scod_fabrica, Me.TxtTip_Trabajador, Me.TxtCod_Trabajador.Text, Me.Txt_Periodo.Text, Snum_corre_planilla, txt_diasppagar, txt_porpagar)
            
            
            'txt_imptot.SelStart = 0
            'txt_imptot.SelLength = Len(txt_imptot.Text)
            'Me.txt_imptot.SetFocus
    Else
            Grabar
           TxtCod_Trabajador = ""
            TxtNom_Trabajador = ""
            txtGlosa = ""
            Txt_Tareo = 0
            TxtCod_Trabajador.SetFocus
            Txt_Dias = 0
    End If
End Sub

Sub Vacaciones()

On Error GoTo Fin

   strSQL = "Rh_Calcula_Vacaciones '" & scod_fabrica & "','" & Me.TxtTip_Trabajador & "','" & Me.TxtCod_Trabajador & "','" & Snum_corre_planilla & "','" & Txt_Dias & "'"
  
   simporte_vacaciones = DevuelveCampo(strSQL, cCONNECT)
    
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub




Function Grabar_Vacaciones() As Boolean
Dim sRows As Integer
On Error GoTo hand
'If Txt_Importe = 0 And Saccion <> "I" Then
'    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
'    Txt_Importe.SetFocus
'    Exit Function
'End If

'If txt_apagar = 0 Then
'    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
'    txt_imptot.SetFocus
'    Exit Function
'End If

If Saccion = "I" Then
Txt_Importe = Txt_Tareo
Txt_Codigo = TxtCod_Trabajador

End If
If Saccion = "U" Then
    Txt_Periodo = Txt_Periodo1
    Me.txtGlosa = Me.txtGlosam
End If

strSQL = "EXEC Rh_Up_Adicionar_Conceptos_Planilla '" & Saccion & "','" & sTipo & "','" & Snum_corre_planilla & _
"','" & scod_fabrica & "','" & sTipo & "','" & Txt_Codigo & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & Replace(txt_apagar, ",", "") & "','" & SANO & "','" & SMES & "','" & vusu & "','" & ComputerName & "','" & Txt_Periodo & "','" & Me.txtGlosa & "','" & txt_diasapagar & "','" & Replace(txt_imptot, ",", "") & "'"
        
Call ExecuteSQL(cCONNECT, strSQL)
Txt_Periodo = ""
Txt_Periodo1 = ""
mostrar

          
Exit Function
hand:
    ErrorHandler err, "Sistema De Planillas"
End Function


Private Sub DTPicker1_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
       SendKeys "{TAB}"
End If
End Sub

Private Sub DTPicker2_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
        Txt_Dias.Text = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
        
        
        'Txt_Dias = DateDiff(Day, Format(DTPicker1.Value, "dd/mm/yyyy"), Format(DTPicker2.Value, "dd/mm/yyyy"))
End If
End Sub

Private Sub DTPicker2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        Txt_Dias = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
        SendKeys "{TAB}"
End If
End Sub

Private Sub DTPicker2_LostFocus()
        Txt_Dias = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
End Sub

Private Sub Form_Load()
Vok = False
TxtTip_Trabajador = sTipo
DTPicker1 = Now
DTPicker2 = Now
Me.chkTodas.Value = False
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ADICIONAR"
        Saccion = "I"
        frm_Grabar.Enabled = True
        
'04/04/2012
        
'            If Flg_VacPagParc = "S" And Me.Txt_Tipo_Concepto.Text = "1" And Me.Txt_Concepto.Text = "23" Then
             
'                MsgBox "El Tipo de Concepto No permite Adicionar este Concepto"
'                Exit Sub
                
'                Me.Cmd_Grabar.Caption = "Calcular"
'                Me.Label6.Visible = False
'                Me.Txt_Tareo.Visible = False
'                Me.Label10.Visible = True
'                Me.Txt_Periodo.Visible = True
'                Me.TxtCod_Trabajador.SetFocus
'                Me.DTPicker1.Visible = True
'                Me.DTPicker2.Visible = True
'                Label24.Visible = True
'                Label25.Visible = True
    
            'Else
            
             
                Me.Cmd_Grabar.Caption = "Adicionar"
                
                If modo = "A" And UCase(sTipo) = "O" And Trim(Txt_Tipo_Concepto.Text) = "4" And Trim(Txt_Concepto.Text) = "47" Then
                  Call MsgBox("No se permite el ingreso de tardanzas para el modo de calculo Automatico", vbExclamation, "Mensaje")
                  Exit Sub
                End If
                
                If modo = "A" And UCase(sTipo) = "E" And Trim(Txt_Tipo_Concepto.Text) = "4" And Trim(Txt_Concepto.Text) = "46" Then
                  Call MsgBox("No se permite el ingreso de tardandas para el modo de calculo Automatico", vbExclamation, "Mensaje")
                  Exit Sub
                End If
                
                
                TxtTip_Trabajador = sTipo
                If DevuelveCampo("select dbo.Rh_Obtiene_Flg_Periodo_Concepto('" & sTipo & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "')", cCONNECT) = "S" Then
                    Label10.Visible = True
                    Txt_Periodo.Visible = True
                Else
                    Label10.Visible = False
                    Txt_Periodo.Visible = False
                End If
                Me.DTPicker1.Visible = False
                Me.DTPicker2.Visible = False
                Label24.Visible = False
                Label25.Visible = False
                TxtCod_Trabajador.SetFocus
                
            'End If

    Case "MODIFICAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        
        '04/04/2012
        'If Flg_VacPagParc = "S" And Me.Txt_Tipo_Concepto.Text = "1" And Me.Txt_Concepto.Text = "23" Then MsgBox "El Tipo de Concepto No permite Modificación": Exit Sub
        
        Saccion = "U"
        frm_Grabar.Enabled = False
        Fra_Ingreso_Conceptos.Caption = "Modificar Conceptos"
        Txt_Codigo = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
        Txt_Importe = GridEX1.Value(GridEX1.Columns("Importe").Index)
        Txt_Periodo1 = GridEX1.Value(GridEX1.Columns("Periodo").Index)
        'Me.txtGlosam = GridEX1.Value(GridEX1.Columns("Glosa").Index)
        Fra_Ingreso_Conceptos.Visible = True
        

           
            If DevuelveCampo("select dbo.Rh_Obtiene_Flg_Periodo_Concepto('" & sTipo & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "')", cCONNECT) = "S" Then
                Label11.Visible = True
                Txt_Periodo1.Visible = True
            Else
                Label11.Visible = False
                Txt_Periodo1.Visible = False
            End If
            Txt_Importe.SetFocus

    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        frm_Grabar.Enabled = False
        Saccion = "D"
        ELIMINAR
        mostrar
    Case "IMPRIMIR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Reporte_excel

    Case "CARGAR"
        FraCME.Visible = True
        'mostrar
    Case "VACACIONES"
    
        If GridEX1.RowCount <= 0 Then
            MsgBox "Ningun Registro...", vbInformation, Me.Caption
            Exit Sub
        End If
        Frame3.Enabled = False
        FrameVacaciones.Visible = True
    Case "SALIR"
        Vok = False
        Unload Me

    End Select
End Sub

Sub Cargar_Cafeteria()

Dim SQL As String
On Error GoTo hand
    
    strSQL = "EXEC RH_CARGA_DATA_CAFETERIA '" & scod_fabrica & "','" & sTipo & "','" & Snum_corre_planilla & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "'"
    'Call ExecuteSQL(cCONNECT, strSQL)
    If ExecuteSQL(cCONNECT, strSQL) = -1 Then
    mostrar
    End If
    
Exit Sub
hand:
    ErrorHandler err, "Cargar cafeteria"

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName
    Case "BUSCAR"
    mostrar
     
    
    If Flg_VacPagParc = "S" And Me.Txt_Tipo_Concepto.Text = "1" And Me.Txt_Concepto.Text = "23" Then
            Me.Label6.Visible = False
            Me.Txt_Tareo.Visible = False
'            Me.Label10.Visible = True
'            Me.Txt_Periodo.Visible = True
            Label23.Visible = True
            Txt_Dias.Visible = True
            Fra_Vacaciones.Enabled = True
    Else
            Me.Label6.Visible = True
            Me.Txt_Tareo.Visible = True
            Label23.Visible = False
            Txt_Dias.Visible = False
            Me.Label10.Visible = False
            Me.Txt_Periodo.Visible = False
            Fra_Vacaciones.Enabled = True
    End If
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
        Fra_Ingreso_Conceptos.Visible = True
            Grabar

        If Vok = True Then
            Call FunctButt1_ActionClick(1, 0, "ADICIONAR")
        End If

Case "CANCELAR"
    Fra_Ingreso_Conceptos.Visible = False
    Vok = False

End Select
End Sub



Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
   Dim SQL As String
        On Error GoTo hand

        If Len(Trim(Txt_Tipo_ConceptoCME.Text)) = 0 Then
            MsgBox "Debe ingresar el tipo de concepto. ", vbCritical, "Sistema De Planilla"
            Txt_Tipo_ConceptoCME.SetFocus
            Exit Sub
        End If
        If Len(Trim(Txt_ConceptoCME.Text)) = 0 Then
            MsgBox "Debe ingresar el concepto. ", vbCritical, "Sistema De Planilla"
            Txt_ConceptoCME.SetFocus
            Exit Sub
        End If

        If MsgBox("Esta seguro de realizar la carga", vbInformation + vbYesNo, "AVISO") = vbYes Then
            strSQL = "EXEC RH_CARGA_DATA_CAFETERIA '" & scod_fabrica & "','" & sTipo & "','" & Snum_corre_planilla & "','" & Txt_Tipo_ConceptoCME.Text & "','" & Txt_ConceptoCME.Text & "'"
            Call ExecuteSQL(cCONNECT, strSQL)
            mostrar

        End If
        FraCME.Visible = False
        Txt_Tipo_Concepto.Text = ""
        Txt_Concepto.Text = ""
        Txt_Des_TipoCME.Text = ""
        Txt_DesconceptoCME.Text = ""
        Exit Sub
hand:
        ErrorHandler err, "Cargar Masiva"
    
Case "CANCELAR"
    FraCME.Visible = False
    Txt_Tipo_Concepto.Text = ""
    Txt_Concepto.Text = ""
    Txt_Des_TipoCME.Text = ""
    Txt_DesconceptoCME.Text = ""
End Select

End Sub



Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "CARGAINCFIJO"
        Call Incentivos
End Select
End Sub

Sub Incentivos()
On Error GoTo hand
    strSQL = "EXEC RH_PLANILLA_LEE_INCENTIVO_FIJO_144 '" & scod_fabrica & "', '" & Snum_corre_planilla & "', '" & sTipo & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    Exit Sub
hand:
    ErrorHandler err, "Sistema De Planillas"
End Sub

Private Sub FunctButt6_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo Fall
Select Case ActionName
    Case "CANCELAR"
            limpiar
            Me.Cmd_Grabar.Caption = "Adicionar"
'            Me.Label6.Visible = True
'            Me.Txt_Tareo.Visible = True
'            Me.Label10.Visible = False
'            Me.Txt_Periodo.Visible = False
            Me.frm_Periodo_Vacacional.Visible = False
            Me.TxtCod_Trabajador.Text = ""
            Me.TxtNom_Trabajador.Text = ""
            Me.Txt_Periodo.Text = ""
            frm_Grabar.Enabled = False
            
    Case "GUARDAR"
    If Val(Me.txt_diasapagar.Text) > Val(Me.txt_diasppagar.Text) Then
        MsgBox "Error, Dias a Pagar no puede ser Mayor a Dias por Pagar"
        Exit Sub
    End If
    If Me.txt_apagar.Text = "" Then MsgBox "Calcular Importe a Pagar": Exit Sub
            'Grabar_Vacaciones
        If Grabar_Vacaciones = True Then
        Else
            Me.Cmd_Grabar.Caption = "Calcular"
            Me.Label6.Visible = False
            Me.Txt_Tareo.Visible = False
            Me.Label10.Visible = True
            Me.Txt_Periodo.Visible = True
            TxtCod_Trabajador = ""
            TxtNom_Trabajador = ""
            txtGlosa = ""
            Txt_Periodo = ""
            limpiar
            Me.frm_Periodo_Vacacional.Visible = False
            mostrar
            TxtCod_Trabajador.SetFocus
        End If
End Select
Exit Sub
Fall:
MsgBox err.Description
End Sub

Private Sub Txt_Dias_GotFocus()
        Txt_Dias = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
End Sub

Private Sub Txt_Dias_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
Else
    Call SoloNumeros(Txt_Dias, KeyAscii, False)
End If

End Sub

Private Sub txt_diasapagar_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    If Val(Me.txt_diasapagar.Text) > Val(Me.txt_diasppagar.Text) Then
        MsgBox "Error, Dias a Pagar no puede ser Mayor a Dias por Pagar"
        Exit Sub
    End If
    If Me.txt_imptot.Enabled = False Then
        Me.txt_apagar.Text = Format(Val(Me.txt_diasapagar.Text) / Val(Me.txt_diasppagar.Text) * Val(Me.txt_porpagar.Text), "#,##0.00")
        FunctButt6.SetFocus
    Else
        Me.txt_apagar.Text = Format(Val(Me.txt_diasapagar.Text) / 30 * Val(Me.txt_imptot.Text), "#,##0.00")
        FunctButt6.SetFocus
    End If
End If
Call SoloNumeros(Me.txt_diasapagar, KeyAscii, False, 2)
End Sub

Private Sub txt_imptot_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    If Val(Me.txt_diasapagar.Text) > Val(Me.txt_diasppagar.Text) Then
        MsgBox "Error, Dias a Pagar no puede ser Mayor a Dias por Pagar"
        Exit Sub
    End If
    'Me.txt_apagar.Text = Format(Val(Me.txt_diasapagar.Text) / 30 * Val(Me.txt_imptot.Text), "#,##0.00")
    Me.txt_apagar.Text = Format(Val(Me.txt_imptot.Text), "#,##0.00") '- txt_pagado
    txt_diasapagar.SelStart = 0
    txt_diasapagar.SelLength = Len(txt_diasapagar.Text)
    txt_diasapagar.SetFocus
End If
Call SoloNumeros(Me.txt_imptot, KeyAscii, True, 2)
End Sub

Private Sub txtGlosam_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt3.SetFocus
    End If
End Sub

Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Txt_Codigo = Format(Txt_Codigo, "0000")
        Txt_Importe.SetFocus
End If

End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Concepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
            
        Else
            Call Me.BUSCA_CONCEPTO(1)
        End If
        FunctButt2.SetFocus
    End If
End Sub

Private Sub Txt_ConceptoCME_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_ConceptoCME.Text) = "" Then
            Call Me.BUSCA_CONCEPTOCME(3)
        Else
            Call Me.BUSCA_CONCEPTOCME(1)
        End If
        FunctButt4.SetFocus
    End If
End Sub


Private Sub Txt_Des_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Des_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTO(3)
        Else
            Call Me.BUSCA_TIPOCONCEPTO(2)
        End If
        Txt_Concepto.SetFocus
    End If
End Sub
Private Sub Txt_Des_TipoCME_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Des_TipoCME.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTOCME(3)
        Else
            Call Me.BUSCA_TIPOCONCEPTOCME(2)
        End If
        Txt_ConceptoCME.SetFocus
    End If
End Sub
Private Sub Txt_Importe_GotFocus()
SelectionText Txt_Importe
End Sub

Private Sub Txt_Importe_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If Txt_Periodo1.Visible = True Then
            Txt_Periodo1.SetFocus
        Else
            Me.txtGlosam.SetFocus
            SelectionText Me.txtGlosam
           'FunctButt3.SetFocus
        End If
Else
    Call SoloNumeros(Txt_Importe, KeyAscii, True, 2)
End If
End Sub

Private Sub Txt_Periodo_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If Me.Txt_Tareo.Visible = False Then
            SendKeys "{TAB}"
            'Cmd_Grabar.SetFocus
        Else
            Me.txtGlosa.SetFocus
        End If
Else
    If Me.Txt_Tareo.Visible = True Then
        Call SoloNumeros(Txt_Tareo, KeyAscii, False)
    End If
End If
Call SoloNumeros(Me.Txt_Periodo, KeyAscii, False, 2)
End Sub

Private Sub Txt_Periodo1_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        'FunctButt3.SetFocus
        Me.txtGlosam.SetFocus
Else
    Call SoloNumeros(Txt_Periodo1, KeyAscii, False)
End If
End Sub

Private Sub Txt_Tareo_GotFocus()
    SelectionText Txt_Tareo
End Sub

Private Sub Txt_Tareo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If Txt_Periodo.Visible = True Then
            Txt_Periodo.SetFocus
            
        Else
            Me.txtGlosa.SetFocus
            'Cmd_Grabar.SetFocus
        End If
        
Else
    Call SoloNumeros(Txt_Tareo, KeyAscii, True, 2)
End If
End Sub

Private Sub Txt_Tipo_Concepto_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo_Concepto.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTO(3)
            
            
        Else
            Call Me.BUSCA_TIPOCONCEPTO(1)
        End If
       Txt_Concepto.SetFocus
    End If

End Sub
Private Sub Txt_Tipo_ConceptoCME_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo_ConceptoCME.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTOCME(3)
            
            
        Else
            Call Me.BUSCA_TIPOCONCEPTOCME(1)
        End If
       Txt_ConceptoCME.SetFocus
    End If

End Sub
Public Sub BUSCA_TIPOCONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipos_Concepto_Planilla WHERE Tip_Concepto = '" & Trim(Me.Txt_Tipo_Concepto.Text) & "'"
                    Me.Txt_Des_Tipo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Tipos_Concepto_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_Tipo.Text) & "%' ORDER BY Tip_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción AS 'Descripción' FROM Rh_Tipos_Concepto_Planilla ORDER BY Tip_Concepto"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo_Concepto = Trim(Codigo)
                        Me.Txt_Des_Tipo = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    Txt_Concepto.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub
Public Sub BUSCA_TIPOCONCEPTOCME(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipos_Concepto_Planilla WHERE Tip_Concepto = '" & Trim(Me.Txt_Tipo_ConceptoCME.Text) & "'"
                    Me.Txt_Des_TipoCME.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Tipos_Concepto_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_TipoCME.Text) & "%' ORDER BY Tip_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción AS 'Descripción' FROM Rh_Tipos_Concepto_Planilla ORDER BY Tip_Concepto"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo_ConceptoCME = Trim(Codigo)
                        Me.Txt_Des_TipoCME = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    Txt_ConceptoCME.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub

Public Sub BUSCA_CONCEPTO(Tipo As Integer)
Dim Sflg As String
Sflg = "S"
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla_Libre WHERE Tip_Planilla = '" & sTipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' and Cod_Concepto='" & Txt_Concepto & "'"
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
'        Case 2, 3:
'                    Dim oTipo As New frmBusqGeneral
'                    Dim rs As New ADODB.Recordset
'                    Set oTipo.oParent = Me
'
'                    If Tipo = 2 Then
'                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & sTipo & "','" & Txt_Tipo_Concepto & "'"
'                    Else
'                        'oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND Flg_Modificable='" & Sflg & "'"
'                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & sTipo & "','" & Txt_Tipo_Concepto & "'"
'
'                    End If
'
'                    oTipo.Cargar_Datos
'                    oTipo.DGridLista.Columns(2).Width = 3500
'                    oTipo.Show 1
'                    If Codigo <> "" Then
'                        Me.Txt_Concepto = Trim(Codigo)
'                        Me.Txt_Desconcepto = Trim(Descripcion)
'
'                    End If
'                    Set oTipo = Nothing
'                    Set rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub

Public Sub BUSCA_CONCEPTOCME(Tipo As Integer)
Dim Sflg As String
Sflg = "S"
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & sTipo & "' AND Tip_Concepto= '" & Txt_Tipo_ConceptoCME & "' and Cod_Concepto='" & Txt_ConceptoCME & "' AND Flg_Modificable='" & Sflg & "'"
                    Me.Txt_DesconceptoCME.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & sTipo & "','" & Txt_Tipo_ConceptoCME & "'"
                    Else
                        'oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND Flg_Modificable='" & Sflg & "'"
                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & sTipo & "','" & Txt_Tipo_ConceptoCME & "'"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_ConceptoCME = Trim(Codigo)
                        Me.Txt_DesconceptoCME = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "Rh_Sm_Muestra_Conceptos_Planilla_Ano_Mes_Bono '" & scod_fabrica & "','" & sTipo & "','" & Snum_corre_planilla & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & vusu & "'"
    

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Call configuragrilla
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub configuragrilla()
    GridEX1.Columns("Num_Corre_Planilla").Width = 0
    GridEX1.Columns("Tip_Planilla").Width = 0
    GridEX1.Columns("Cod_Fabrica").Width = 0
    GridEX1.Columns("Total").Width = 0
    
    GridEX1.Columns("Codigo").Width = 700
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
      
    GridEX1.Columns("Trabajador").Width = 3500
    GridEX1.Columns("Trabajador").Caption = "Trabajador"
    GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Costo").Width = 3000
    GridEX1.Columns("Costo").Caption = "Centro Costo"
    GridEX1.Columns("Costo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Concepto").Width = 800
    
    
   GridEX1.Columns("Importe").Width = 1000
   GridEX1.Columns("Importe").Caption = "Importe"
   GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("Importe").Format = "#,##0.00"
    
   GridEX1.Columns("Fec_Cese").Width = 1200
   GridEX1.Columns("Fec_Cese").Caption = "Fecha Cese"
   GridEX1.Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Fec_Cese").Width = 1200
   GridEX1.Columns("Fec_Cese").Caption = "Fecha Cese"
   GridEX1.Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter
   
   
   GridEX1.Columns("Periodo").Width = 1000
   GridEX1.Columns("Periodo").Caption = "Periodo"
   GridEX1.Columns("Periodo").HeaderAlignment = jgexAlignCenter
   
   
   GridEX1.Columns("Ingreso").Width = 1200
   GridEX1.Columns("Ingreso").Caption = "Ingreso"
   GridEX1.Columns("Ingreso").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Ingreso").Width = 1200
   GridEX1.Columns("Ingreso").Caption = "Ingreso"
   GridEX1.Columns("Ingreso").HeaderAlignment = jgexAlignCenter
   
   
   GridEX1.Columns("Sel").Width = 400
   GridEX1.Columns("Sel").Caption = "Sel"
   GridEX1.Columns("Sel").HeaderAlignment = jgexAlignCenter
   
       
    GridEX1.Columns("GLOSA").Width = 2000
    GridEX1.Columns("GLOSA").Caption = "GLOSA"
    GridEX1.Columns("GLOSA").HeaderAlignment = jgexAlignCenter
        
    GridEX1.Columns("Neto").Width = 800
    GridEX1.Columns("Neto").Caption = "Neto"
    GridEX1.Columns("Neto").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Prendas").Width = 800
    GridEX1.Columns("Prendas").Caption = "Prendas"
    GridEX1.Columns("Prendas").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("Neto").Format = "#,##0.00"
    GridEX1.Columns("Prendas").Format = "#,##0.00"
    
    
    Txt_Monto = Format(GridEX1.Value(GridEX1.Columns("tOTAL").Index), "#,##0.00")
End Sub


Sub Grabar()
Dim sRows As Integer
On Error GoTo hand
If Txt_Importe = 0 And Saccion <> "I" Then
    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
    Txt_Importe.SetFocus
    Exit Sub
End If

If Txt_Tareo = 0 And Saccion = "I" And (Me.Txt_Tipo_Concepto.Text <> "1" And Me.Txt_Concepto.Text <> "23") Then
    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
    Txt_Tareo.SetFocus
    Exit Sub
End If

If Saccion = "I" And (Me.Txt_Tipo_Concepto.Text + Me.Txt_Concepto.Text <> "123") Then
    Txt_Importe = Txt_Tareo
    Txt_Codigo = TxtCod_Trabajador
End If

If Saccion = "I" And (Me.Txt_Tipo_Concepto.Text + Me.Txt_Concepto.Text = "123") Then
    Txt_Importe = simporte_vacaciones
    Txt_Codigo = TxtCod_Trabajador
End If

If Saccion = "U" Then
    Txt_Periodo = Txt_Periodo1
    Me.txtGlosa = Me.txtGlosam
End If


strSQL = "EXEC Rh_Up_Adicionar_Conceptos_Planilla '" & Saccion & "','" & sTipo & "','" & Snum_corre_planilla & _
"','" & scod_fabrica & "','" & sTipo & "','" & Txt_Codigo & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & Txt_Importe & "','" & SANO & "','" & SMES & "','" & vusu & "','" & ComputerName & "','" & Txt_Periodo & "','" & Me.txtGlosa & "','" & Txt_Dias & "',0,'" & Format(DTPicker1, "dd/mm/yyyy") & "','" & Format(DTPicker2, "dd/mm/yyyy") & "'"
        


Call ExecuteSQL(cCONNECT, strSQL)
Txt_Periodo = ""
Txt_Periodo1 = ""
mostrar
Vok = True
Fra_Ingreso_Conceptos.Visible = False

          
Exit Sub
hand:
    ErrorHandler err, "Sistema De Planillas"
End Sub

'jjj
Sub ELIMINAR()
Dim SQL As String
Dim codigos As String

On Error GoTo hand
    
    Saccion = "D"
   sTit = "Eliminar Este Concepto del Trabajador"
    
   If MsgBox("Desea Eliminar Concepto Trabajador...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    codigos = conceptosSelc
    
    If Trim(codigos) = "" Then
    Call MsgBox("Selecione los trabajadores", vbInformation, "Mensaje")
    Exit Sub
    End If
    'Right(GridEX1.Value(GridEX1.Columns("codigo").Index), 4)
 
    strSQL = "EXEC Rh_Up_Adicionar_Conceptos_Planilla 'D','" & sTipo & "','" & Snum_corre_planilla & _
    "','" & scod_fabrica & "','" & sTipo & "','" & codigos & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & Txt_Importe & "',0,'" & SANO & "','" & SMES & "','','','','',0,'" & Format(DTPicker1, "DD/MM/YYYY") & "','" & Format(DTPicker2, "DD/MM/YYYY") & "'"
    
    Call ExecuteSQL(cCONNECT, strSQL)
   
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "Sistema De Planillas"
End Sub


Sub Vacaciones_Excel(Codigo As String, trabajador As String, Ingreso As String, IniVaca As String, FinVaca, Dias As String, Periodo As String)
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim Dtipo As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rpt_GoceVacaciones.XLT"
'    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Codigo, trabajador, Format(Ingreso, "dd/mm/yyyy"), Format(IniVaca, "dd/mm/yyyy"), Format(FinVaca, "dd/mm/yyyy"), Dias, Periodo, cCONNECT, IIf(OptImprimir.Value = True, "1", "0")
    Screen.MousePointer = vbNormal
    If OptVisualizarVacaciones.Value = True Then
        oo.Visible = True
    End If
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox err.Description, vbCritical, "Impresion"
End Sub



Sub Reporte_excel()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim Dtipo As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rh_Conceptos_Tareo.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, SanoSemana, Txt_Concepto + "-" + Txt_Desconcepto
    Screen.MousePointer = vbNormal
    oo.Visible = True
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Consulta de Mov. Tela Cruda " & err.Description, vbCritical, "Impresion"
End Sub



Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    If Txt_Tareo.Visible = True Then
        Txt_Tareo.SetFocus
    Else
        Me.Txt_Periodo.SetFocus
    End If
End If
End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Cmd_Grabar.SetFocus
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        If Txt_Tareo.Visible = False Then
            Me.Txt_Periodo.SetFocus
        Else
            Txt_Tareo.SetFocus
        End If
    End If
End Sub
Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null "
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador='" & sTipo & "' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null"
    'oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & Scod_Fabrica & "' and Fec_Cese is null"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null"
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
Set rs = Nothing
End Sub


Function Calcular(ByVal fabrica As String, ByVal tip As String, ByVal Codigo As String, _
ByVal Periodo As String, ByVal Dias As TextBox, imppagar As TextBox, _
imptotal As TextBox, ByVal imppagado As TextBox, ByVal diaspagados As TextBox, _
dias_a_pagar As TextBox, ByVal importe_a_pagar As TextBox)

Dim cn As New ADODB.Connection
Dim CMD As New ADODB.Command

Dim vPrimer As String


On Error GoTo Fall
cn.Open cCONNECT
cn.CursorLocation = adUseClient



With CMD
    Set .ActiveConnection = cn
    
    .CommandType = adCmdStoredProc
    .CommandText = "rh_muestra_importes_dias_por_cancelar_periodo_vacacional"
    '.CommandText = "Rh_Calcula_Vacaciones"
    
    
           
    
    .Parameters.Append .CreateParameter("@cod_fabrica", adChar, adParamInput, 3, fabrica)
    .Parameters.Append .CreateParameter("@tip_planilla", adChar, adParamInput, 1, tip)
    .Parameters.Append .CreateParameter("@tip_trabajador", adChar, adParamInput, 1, tip)
    .Parameters.Append .CreateParameter("@cod_trabajador", adChar, adParamInput, 4, Codigo)
    .Parameters.Append .CreateParameter("@periodo", adChar, adParamInput, 4, Periodo)
    .Parameters.Append .CreateParameter("@dias_por_pagar", adDouble, adParamOutput, 18)
    .Parameters.Append .CreateParameter("@importe_por_pagar", adDouble, adParamOutput, 18)
    .Parameters.Append .CreateParameter("@primer_pago", adChar, adParamOutput, 1)
    .Parameters.Append .CreateParameter("@importe_total", adDouble, adParamOutput, 18)
    .Parameters.Append .CreateParameter("@importe_pagado", adDouble, adParamOutput, 18)
    .Parameters.Append .CreateParameter("@dias_pagados", adDouble, adParamOutput, 18)
  .Execute
End With
'Calcular(Scod_Fabrica, sTipo, Me.TxtCod_Trabajador.Text, Me.Txt_Periodo.Text, _
txt_diasppagar, txt_porpagar, txt_imptot, txt_pagado, txt_diaspag, txt_diasapagar, txt_apagar)
'(ByVal Fabrica As String, ByVal Tip As String, ByVal codigo As String, ByVal Periodo As String, _
ByVal dias As TextBox, imppagar As TextBox, _
imptotal As TextBox, ByVal imppagado As TextBox, ByVal diaspagados As TextBox, _
dias_a_pagar As TextBox, ByVal importe_a_pagar As TextBox)
vPrimer = CMD.Parameters.Item("@primer_pago").Value
vPrimer = "N"
If vPrimer = "S" Then
    Dias.Text = "30"
    imppagar.Text = "0.00"
    imptotal.Text = "0.00"
    imppagado.Text = "0.00"
    diaspagados.Text = "0"
    dias_a_pagar.Text = "30"

    Call DBotones
Else
    Dias.Text = CMD.Parameters.Item("@dias_por_pagar").Value
    imppagar.Text = CMD.Parameters.Item("@importe_por_pagar").Value
    imptotal.Text = CMD.Parameters.Item("@importe_total").Value
    imppagado.Text = CMD.Parameters.Item("@importe_pagado").Value
    diaspagados.Text = CMD.Parameters.Item("@dias_pagados").Value
    dias_a_pagar.Text = CMD.Parameters.Item("@dias_por_pagar").Value
    Call DBotones
    'Call HBotones
End If
cn.Close
Set cn = Nothing
Set CMD = Nothing
Set rs = Nothing

Exit Function
Fall:
Set cn = Nothing
Set CMD = Nothing
Set rs = Nothing
'cn.Close
End Function

Sub DBotones()
    Me.txt_apagar.Enabled = False
'    Me.txt_diasapagar.Enabled = False
    Me.txt_diaspag.Enabled = False
    Me.txt_diasppagar.Enabled = False
    Me.txt_imptot.Enabled = True
    Me.txt_pagado.Enabled = False
    Me.txt_porpagar.Enabled = False
End Sub
Sub HBotones()
    Me.txt_apagar.Enabled = False
'    Me.txt_diasapagar.Enabled = True
    Me.txt_diaspag.Enabled = False
    Me.txt_diasppagar.Enabled = False
    Me.txt_imptot.Enabled = False
    Me.txt_pagado.Enabled = False
    Me.txt_porpagar.Enabled = False
End Sub

Sub limpiar()
    Me.txt_apagar.Text = ""
    Me.txt_diasapagar.Text = ""
    Me.txt_diaspag.Text = ""
    Me.txt_diasppagar.Text = ""
    Me.txt_imptot.Text = ""
    Me.txt_pagado.Text = ""
    Me.txt_porpagar.Text = ""
End Sub
