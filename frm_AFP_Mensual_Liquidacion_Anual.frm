VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frm_AFP_Liquidacion_Anual 
   Caption         =   "Liquidación Anual de Aportes - AFP"
   ClientHeight    =   8295
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12585
   LinkTopic       =   "Form1"
   ScaleHeight     =   8295
   ScaleWidth      =   12585
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   3
      Top             =   -15
      Width           =   12495
      Begin VB.TextBox Txtcod_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1440
         MaxLength       =   3
         TabIndex        =   9
         Text            =   "002"
         Top             =   255
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   8
         Text            =   "HIALPESA"
         Top             =   255
         Width           =   3705
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1920
         TabIndex        =   7
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1440
         TabIndex        =   6
         Top             =   600
         Width           =   495
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1440
         TabIndex        =   4
         Top             =   960
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   62259203
         CurrentDate     =   38779
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   11040
         TabIndex        =   5
         Top             =   480
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   600
         Width           =   1125
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   960
         Width           =   285
      End
   End
   Begin VB.Frame Frame2 
      Height          =   6255
      Left            =   0
      TabIndex        =   1
      Top             =   1320
      Width           =   12495
      Begin GridEX20.GridEX GridEX1 
         Height          =   6015
         Left            =   60
         TabIndex        =   2
         Top             =   120
         Width           =   12375
         _ExtentX        =   21828
         _ExtentY        =   10610
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frm_AFP_Mensual_Liquidacion_Anual.frx":0000
         Column(2)       =   "frm_AFP_Mensual_Liquidacion_Anual.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frm_AFP_Mensual_Liquidacion_Anual.frx":016C
         FormatStyle(2)  =   "frm_AFP_Mensual_Liquidacion_Anual.frx":02A4
         FormatStyle(3)  =   "frm_AFP_Mensual_Liquidacion_Anual.frx":0354
         FormatStyle(4)  =   "frm_AFP_Mensual_Liquidacion_Anual.frx":0408
         FormatStyle(5)  =   "frm_AFP_Mensual_Liquidacion_Anual.frx":04E0
         FormatStyle(6)  =   "frm_AFP_Mensual_Liquidacion_Anual.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frm_AFP_Mensual_Liquidacion_Anual.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   8295
      TabIndex        =   0
      Top             =   7650
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   900
      Custom          =   $"frm_AFP_Mensual_Liquidacion_Anual.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frm_AFP_Liquidacion_Anual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
