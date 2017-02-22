VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Show_IngreFijos 
   ClientHeight    =   6315
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10095
   LinkTopic       =   "Form1"
   ScaleHeight     =   6315
   ScaleWidth      =   10095
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3720
      TabIndex        =   1
      Top             =   5640
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Show_IngreFijos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   5535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9975
      Begin VB.TextBox Txt_Importe 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   21
         Text            =   "0"
         Top             =   4920
         Width           =   1095
      End
      Begin VB.TextBox Txt_Desconcepto 
         Height          =   300
         Left            =   2040
         TabIndex        =   17
         Top             =   4560
         Width           =   2175
      End
      Begin VB.TextBox Txt_Concepto 
         Height          =   300
         Left            =   1560
         TabIndex        =   16
         Top             =   4560
         Width           =   495
      End
      Begin VB.TextBox Txt_Des_Tipo 
         Height          =   300
         Left            =   2040
         TabIndex        =   15
         Top             =   4200
         Width           =   2175
      End
      Begin VB.TextBox Txt_Tipo_Concepto 
         Height          =   300
         Left            =   1560
         TabIndex        =   14
         Top             =   4200
         Width           =   495
      End
      Begin VB.Frame Frame3 
         Height          =   2655
         Left            =   120
         TabIndex        =   3
         Top             =   1320
         Width           =   9855
         Begin GridEX20.GridEX GridEX1 
            Height          =   2295
            Left            =   120
            TabIndex        =   4
            Top             =   240
            Width           =   9495
            _ExtentX        =   16748
            _ExtentY        =   4048
            Version         =   "2.0"
            AutomaticSort   =   -1  'True
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "Frm_Show_IngreFijos.frx":0093
            Column(2)       =   "Frm_Show_IngreFijos.frx":015B
            FormatStylesCount=   6
            FormatStyle(1)  =   "Frm_Show_IngreFijos.frx":01FF
            FormatStyle(2)  =   "Frm_Show_IngreFijos.frx":0337
            FormatStyle(3)  =   "Frm_Show_IngreFijos.frx":03E7
            FormatStyle(4)  =   "Frm_Show_IngreFijos.frx":049B
            FormatStyle(5)  =   "Frm_Show_IngreFijos.frx":0573
            FormatStyle(6)  =   "Frm_Show_IngreFijos.frx":062B
            ImageCount      =   0
            PrinterProperties=   "Frm_Show_IngreFijos.frx":070B
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1215
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   9735
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   495
            Left            =   8160
            TabIndex        =   13
            Top             =   360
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
         Begin VB.Frame Fra_TipoTrabajador 
            Height          =   975
            Left            =   120
            TabIndex        =   5
            Top             =   120
            Width           =   5775
            Begin VB.TextBox TxtTip_Trabajador 
               Height          =   285
               Left            =   960
               MaxLength       =   1
               TabIndex        =   10
               Text            =   "E"
               Top             =   555
               Width           =   420
            End
            Begin VB.TextBox TxtCod_Trabajador 
               Height          =   285
               Left            =   1440
               MaxLength       =   4
               TabIndex        =   9
               Top             =   555
               Width           =   780
            End
            Begin VB.TextBox TxtNom_Trabajador 
               Height          =   285
               Left            =   2280
               TabIndex        =   8
               Top             =   555
               Width           =   3105
            End
            Begin VB.TextBox Txtcod_Fabrica 
               Enabled         =   0   'False
               Height          =   285
               Left            =   960
               MaxLength       =   3
               TabIndex        =   7
               Text            =   "001"
               Top             =   240
               Width           =   705
            End
            Begin VB.TextBox TxtNom_Fabrica 
               Enabled         =   0   'False
               Height          =   285
               Left            =   1680
               TabIndex        =   6
               Text            =   "HIALPESA"
               Top             =   240
               Width           =   3705
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Trabajador:"
               Height          =   195
               Left            =   120
               TabIndex        =   12
               Top             =   540
               Width           =   810
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Fabrica:"
               Height          =   195
               Left            =   120
               TabIndex        =   11
               Top             =   225
               Width           =   570
            End
         End
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Importe"
         Height          =   195
         Left            =   240
         TabIndex        =   20
         Top             =   4920
         Width           =   525
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   19
         Top             =   4560
         Width           =   690
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   4200
         Width           =   1050
      End
   End
End
Attribute VB_Name = "Frm_Show_IngreFijos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
