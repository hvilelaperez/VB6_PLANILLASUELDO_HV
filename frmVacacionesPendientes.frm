VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmVacacionesPendientes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Vacaciones Pendientes"
   ClientHeight    =   10590
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11430
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10590
   ScaleWidth      =   11430
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FamMasivo 
      Caption         =   "MASIVO"
      Height          =   1185
      Left            =   2640
      TabIndex        =   35
      Top             =   4680
      Visible         =   0   'False
      Width           =   6015
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "CANCELAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4740
         TabIndex        =   41
         Top             =   630
         Width           =   1035
      End
      Begin VB.CommandButton cmdGuardar2 
         Caption         =   "GUARDAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4740
         TabIndex        =   40
         Top             =   240
         Width           =   1035
      End
      Begin MSComCtl2.DTPicker DTPIni 
         Height          =   345
         Left            =   900
         TabIndex        =   38
         Top             =   480
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   609
         _Version        =   393216
         Format          =   78970881
         CurrentDate     =   40996
      End
      Begin MSComCtl2.DTPicker DTPFin 
         Height          =   345
         Left            =   3180
         TabIndex        =   39
         Top             =   480
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   609
         _Version        =   393216
         Format          =   78970881
         CurrentDate     =   40996
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fin"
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
         Left            =   2640
         TabIndex        =   37
         Top             =   540
         Width           =   225
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Inicio"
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
         Left            =   240
         TabIndex        =   36
         Top             =   540
         Width           =   420
      End
   End
   Begin VB.CheckBox CheckTodos 
      BackColor       =   &H00C0C0C0&
      Caption         =   "TODOS"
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
      Height          =   180
      Left            =   9000
      TabIndex        =   31
      Top             =   1380
      Width           =   855
   End
   Begin VB.CheckBox CheckExpandir 
      BackColor       =   &H00C0C0C0&
      Caption         =   "EXPANDIR"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   180
      Left            =   9900
      TabIndex        =   30
      Top             =   1380
      Width           =   1185
   End
   Begin VB.Frame famCabecera 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1245
      Left            =   0
      TabIndex        =   1
      Top             =   -60
      Width           =   11385
      Begin VB.OptionButton OptTrabajador 
         BackColor       =   &H00E0E0E0&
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
         Height          =   180
         Index           =   0
         Left            =   180
         TabIndex        =   10
         Top             =   255
         Width           =   1905
      End
      Begin VB.TextBox txtDesTraFnd 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3420
         TabIndex        =   9
         Top             =   810
         Width           =   5445
      End
      Begin VB.TextBox txtCodTraFnd 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2130
         TabIndex        =   8
         Top             =   810
         Width           =   1275
      End
      Begin VB.OptionButton OptTrabajador 
         BackColor       =   &H00E0E0E0&
         Caption         =   "X CENTRO DE COSTO"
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
         Height          =   180
         Index           =   1
         Left            =   180
         TabIndex        =   7
         Top             =   555
         Width           =   1935
      End
      Begin VB.TextBox txtDescripcion_CC 
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3420
         TabIndex        =   6
         Top             =   510
         Width           =   5445
      End
      Begin VB.TextBox txtcod_CentroCosto 
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2130
         TabIndex        =   5
         Top             =   510
         Width           =   1275
      End
      Begin VB.OptionButton OptTrabajador 
         BackColor       =   &H00E0E0E0&
         Caption         =   "X TRABAJADOR"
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
         Index           =   2
         Left            =   180
         TabIndex        =   4
         Top             =   855
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.TextBox txtTip_Planilla 
         Alignment       =   2  'Center
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2130
         TabIndex        =   3
         Top             =   210
         Width           =   345
      End
      Begin VB.CommandButton cmdBuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&BUSCAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   10200
         Picture         =   "frmVacacionesPendientes.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   240
         Width           =   1005
      End
   End
   Begin GridEX20.GridEX gvwIngresoVacaciones 
      Height          =   7965
      Left            =   0
      TabIndex        =   0
      Top             =   1200
      Width           =   11385
      _ExtentX        =   20082
      _ExtentY        =   14049
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      MethodHoldFields=   -1  'True
      BackColorGBBox  =   12632256
      HeaderFontBold  =   -1  'True
      HeaderFontSize  =   6.75
      HeaderFontWeight=   700
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   270
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmVacacionesPendientes.frx":0102
      Column(2)       =   "frmVacacionesPendientes.frx":01CA
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmVacacionesPendientes.frx":026E
      FormatStyle(2)  =   "frmVacacionesPendientes.frx":0396
      FormatStyle(3)  =   "frmVacacionesPendientes.frx":0446
      FormatStyle(4)  =   "frmVacacionesPendientes.frx":04FA
      FormatStyle(5)  =   "frmVacacionesPendientes.frx":0626
      FormatStyle(6)  =   "frmVacacionesPendientes.frx":06DE
      FormatStyle(7)  =   "frmVacacionesPendientes.frx":07BE
      ImageCount      =   0
      PrinterProperties=   "frmVacacionesPendientes.frx":090E
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00C0C0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   0
      TabIndex        =   11
      Top             =   9090
      Width           =   11385
      Begin VB.CommandButton cmdGuardarMasivo 
         Caption         =   "MASIVO"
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
         Height          =   405
         Left            =   10170
         TabIndex        =   34
         Top             =   180
         Width           =   1035
      End
      Begin VB.CommandButton cmdGuardar 
         Caption         =   "GUARDAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   10170
         TabIndex        =   28
         Top             =   600
         Width           =   1035
      End
      Begin VB.CommandButton cmdSalir 
         Caption         =   "SALIR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   10170
         TabIndex        =   27
         Top             =   1020
         Width           =   1035
      End
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   945
         Left            =   210
         TabIndex        =   12
         Top             =   390
         Width           =   9795
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS DESC.FISICO POR TOMAR"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   180
            Left            =   6660
            TabIndex        =   33
            Top             =   450
            Width           =   2595
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DDFPT :"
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
            Height          =   180
            Left            =   5970
            TabIndex        =   32
            Top             =   240
            Width           =   600
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DSNGP :"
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
            Height          =   180
            Left            =   2850
            TabIndex        =   26
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS SIN PAGO NO EN GP"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   180
            Left            =   3510
            TabIndex        =   25
            Top             =   240
            Width           =   2130
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DA      :"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   180
            Left            =   2850
            TabIndex        =   24
            Top             =   660
            Width           =   555
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS ASIGNADOS"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   180
            Left            =   3510
            TabIndex        =   23
            Top             =   660
            Width           =   1485
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DV     :"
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
            Height          =   180
            Left            =   120
            TabIndex        =   22
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS VACACIONES"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   180
            Left            =   810
            TabIndex        =   21
            Top             =   240
            Width           =   1605
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DVP   :"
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
            Height          =   180
            Left            =   120
            TabIndex        =   20
            Top             =   450
            Width           =   510
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS VAC. PAGADAS"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   180
            Left            =   810
            TabIndex        =   19
            Top             =   450
            Width           =   1725
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "S/.VP :"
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
            Height          =   180
            Left            =   120
            TabIndex        =   18
            Top             =   660
            Width           =   540
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IMP. VAC. PAGADAS"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   180
            Left            =   810
            TabIndex        =   17
            Top             =   660
            Width           =   1665
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DVPP:"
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
            Height          =   180
            Left            =   2850
            TabIndex        =   16
            Top             =   450
            Width           =   480
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS VAC. POR PAGAR"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   180
            Left            =   3510
            TabIndex        =   15
            Top             =   450
            Width           =   1875
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DDFTP :"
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
            Height          =   180
            Left            =   5970
            TabIndex        =   14
            Top             =   450
            Width           =   600
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS DESC.FISICO TOMADO"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   180
            Left            =   6660
            TabIndex        =   13
            Top             =   240
            Width           =   2355
         End
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "CUADRO DE LEYENDA"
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
         Left            =   210
         TabIndex        =   29
         Top             =   240
         Width           =   1635
      End
   End
End
Attribute VB_Name = "frmVacacionesPendientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Indice As String
Public Codigo As String
Public Descripcion As String
Public sTipo As String
Public Tip_Planilla As String
Public num_corre As String
Private fabrica As String
Private sDiasVac As Integer
Private sDiasVacPen As Integer
Private diasVac  As Integer
Private C As Integer
Private blSW_Consulta As Boolean
Private blSW_Editando As Boolean
Private FechaAnterior As String


Private Sub cmdCancelar_Click()
    FamMasivo.Visible = False
    famCabecera.Enabled = True
    gvwIngresoVacaciones.Enabled = True
    Frame3.Enabled = True
End Sub

Private Sub cmdGuardar2_Click()
    On Error GoTo SALTO_ERROR

    Dim strSQL As String
    Dim oRs As New ADODB.Recordset
    Dim sCodigo As String
    Dim sFechaInicio As String
    Dim sFechafin As String
    Dim sPeriodo As String
    Dim pc As String
    Dim sDiasxPagar As Integer
    
    strSQL = "EXEC RH_PLANILLAS_ELIMINA_TAREO_VACACIONES '" & Trim(txtTip_Planilla.Text) & "','" & num_corre & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    
    pc = ComputerName
    
    gvwIngresoVacaciones.Update
    Set oRs = gvwIngresoVacaciones.ADORecordset
    
    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("CHK").Value) = True Then

            sCodigo = Right(oRs.Fields("CODIGO").Value, 4)
            sFechaInicio = DTPIni.Value
            sFechafin = DTPFin.Value
            sPeriodo = oRs.Fields("periodo").Value
            sDiasxPagar = oRs.Fields("DIAS_VACACIONES_POR_PAGAR").Value


            strSQL = "EXEC RH_INSERTA_VACACIONES_TRABAJADORES '" & Trim(txtTip_Planilla.Text) & _
                                                  "', '" & num_corre & _
                                                  "', '" & fabrica & _
                                                  "', '" & Trim(txtTip_Planilla.Text) & _
                                                  "', '" & sCodigo & _
                                                  "', '" & vusu & _
                                                  "', '" & pc & _
                                                  "', '" & sFechaInicio & _
                                                  "', '" & sFechafin & _
                                                  "', '" & sPeriodo & _
                                                  "', '" & sDiasxPagar & "'"
                                                  
                                                  
            ExecuteSQL cCONNECT, strSQL
        
        End If
        
        oRs.MoveNext
    Loop


    MsgBox "Transacion(es) regstradas satisfactoriamente...", vbInformation, Me.Caption
    cmdCancelar_Click
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption

End Sub

Private Sub cmdGuardarMasivo_Click()
    FamMasivo.Visible = True
    famCabecera.Enabled = False
    gvwIngresoVacaciones.Enabled = False
    Frame3.Enabled = False
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    blSW_Consulta = False
    blSW_Editando = False
    Indice = 2
    
    txtTip_Planilla.Text = Tip_Planilla
    
    HabilitaCtrlBusqueda
    fabrica = "001"
    Call OptTrabajador_Click(2)
End Sub

Private Sub HabilitaCtrlBusqueda()
    txtTip_Planilla.Enabled = False
    txtcod_CentroCosto.Enabled = True
    txtDescripcion_CC.Enabled = True
    txtCodTraFnd.Enabled = False
    txtDesTraFnd.Enabled = False
End Sub

Private Sub gvwIngresoVacaciones_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
   Select Case gvwIngresoVacaciones.Columns(ColIndex).Key
     Case "FECHAINICIO", "FECHAFIN"
        Cancel = False
        blSW_Editando = True
        FechaAnterior = OldValue
     Case "CHK"
        If CBool(gvwIngresoVacaciones.Value(gvwIngresoVacaciones.Columns("CHK").Index)) = False Then
            Cancel = True
            Exit Sub
        Else
            Cancel = False
        End If
     Case "DIASASIGNADOS"
        Cancel = False
     Case Else
        If blSW_Editando = False Then
            Cancel = True
        Else
            Cancel = False
        End If
   End Select
End Sub

Private Sub gvwIngresoVacaciones_AfterColEdit(ByVal ColIndex As Integer)
    On Error GoTo SALTO_ERROR
    
    Dim sCampo As String
    sCampo = gvwIngresoVacaciones.Columns(ColIndex).Key

    Select Case sCampo
        Case "FECHAINICIO", "FECHAFIN"
            Dim iDiasVac As Integer
            Dim iDiasPen As Integer
        
            With gvwIngresoVacaciones
                .Update
                If CBool(.Value(.Columns("CHK").Index)) = True Then
                    iDiasVac = DateDiff("D", .Value(.Columns("FECHAINICIO").Index), .Value(.Columns("FECHAFIN").Index)) + 1
                    iDiasPen = .Value(.Columns("DIAS_VACACIONES_POR_PAGAR").Index)
        
                    .Value(.Columns("DIASASIGNADOS").Index) = iDiasVac
        
'                    If iDiasVac > iDiasPen Then
'                        MsgBox "Rango de fechas no permitido, dias exceden a lo pendiente por pagar...", vbExclamation, Me.Caption
'                        .Value(.Columns("DIASASIGNADOS").Index) = 0
'                        .Value(.Columns(sCampo).Index) = FechaAnterior
'                    Else
'                        If iDiasVac > 0 Then
'                            blSW_Editando = True
'                            .Value(.Columns("DIASASIGNADOS").Index) = iDiasVac
'                        Else
'                            MsgBox "Rango de fechas no permitido,fecha inicial mayor que la final...", vbExclamation, Me.Caption
'                            .Value(.Columns(sCampo).Index) = FechaAnterior
'                        End If
'                    End If
                End If
            End With
            
        Case Else
            
    End Select
    blSW_Editando = False
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub gvwIngresoVacaciones_RowFormat(RowBuffer As GridEX20.JSRowData)
    If blSW_Editando = True Then Exit Sub
    If gvwIngresoVacaciones.RowCount = 0 Then Exit Sub
        
    Dim fmtConTipoRegistro As JSFmtCondition
    Set fmtConTipoRegistro = gvwIngresoVacaciones.FmtConditions.Add(gvwIngresoVacaciones.Columns("DIASASIGNADOS").Index, jgexConditionOperatorConstants.jgexGreaterThan, 0)

    With fmtConTipoRegistro.FormatStyle
        .ForeColor = &H8000&
        .FontSize = 8
    End With
End Sub

Private Sub OptTrabajador_Click(Index As Integer)
Indice = Index
Select Case Indice
Case 0
    txtTip_Planilla.Enabled = False
    txtcod_CentroCosto.Enabled = False
    txtDescripcion_CC.Enabled = False
    txtCodTraFnd.Enabled = False
    txtDesTraFnd.Enabled = False
    
    Call limpiactrlBus
    Set gvwIngresoVacaciones.ADORecordset = Nothing
    
Case 1
    txtTip_Planilla.Enabled = False
    txtcod_CentroCosto.Enabled = True
    txtDescripcion_CC.Enabled = True
    txtCodTraFnd.Enabled = False
    txtDesTraFnd.Enabled = False
    
    Call limpiactrlBus
    Set gvwIngresoVacaciones.ADORecordset = Nothing

Case 2
    txtTip_Planilla.Enabled = False
    txtcod_CentroCosto.Enabled = False
    txtDescripcion_CC.Enabled = False
    txtCodTraFnd.Enabled = True
    txtDesTraFnd.Enabled = True
    
    Call limpiactrlBus
    Set gvwIngresoVacaciones.ADORecordset = Nothing

End Select

End Sub

'''====================================inicio Busquedas

Private Sub txtcod_CentroCosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Call Busca_Opcion("Cod_CenCost", "Descripcion", "Rh_Centros_Costos  where ", txtcod_CentroCosto, txtDescripcion_CC, 1, Me)
End Sub

Private Sub txtDescripcion_CC_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Call Busca_Opcion("Cod_CenCost", "Descripcion", "Rh_Centros_Costos  where ", txtcod_CentroCosto, txtDescripcion_CC, 2, Me)
End Sub

Private Sub txtDesTraFnd_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Opcion("TIP_TRABAJADOR + COD_TRABAJADOR", "RTRIM(APELLIDO_PATERNO) + ' ' + RTRIM(APELLIDO_MATERNO) + ' ' + RTRIM(NOMBRE_TRABAJADOR)", "TG_OPERARIO  where Tip_Trabajador ='" & Trim(txtTip_Planilla.Text) & "' and  ", txtCodTraFnd, txtDesTraFnd, 2, Me)
    cmdBuscar.SetFocus
End If
End Sub
Private Sub txtCodTraFnd_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Opcion("TIP_TRABAJADOR + COD_TRABAJADOR", "RTRIM(APELLIDO_PATERNO) + ' ' + RTRIM(APELLIDO_MATERNO) + ' ' + RTRIM(NOMBRE_TRABAJADOR)", "TG_OPERARIO  where Tip_Trabajador ='" & Trim(txtTip_Planilla.Text) & "' and  ", txtCodTraFnd, txtDesTraFnd, 1, Me)
    cmdBuscar.SetFocus
End If
End Sub

Public Sub Busca_Opcion(strCampo1 As String, strCampo2 As String, strTabla As String, TxtCod As TextBox, txtDes As TextBox, Opcion As Integer, frmME As Form)
On Error GoTo Fin

Dim rstAux As ADODB.Recordset, strSQL As String

    strSQL = "Select " & strCampo1 & " AS Cod," & strCampo2 & " as Descripcion from " & strTabla

    TxtCod = Trim(TxtCod)
    txtDes = Trim(txtDes)
    
    
    Select Case Opcion
    Case 1: strSQL = strSQL & strCampo1 & " like '%" & TxtCod & "%'"
    Case 2: strSQL = strSQL & strCampo2 & " like '%" & txtDes & "%'"
    End Select
    
    strSQL = strSQL & " ORDER BY " & strCampo2 & " ASC "
    
    TxtCod = ""
    txtDes = ""
    
    With frmBusqGeneral
        Set .oParent = frmME
        .sQuery = strSQL
        .Cargar_Datos
        
        frmME.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        Else
          frmME.Codigo = ".."
        End If
        
        If frmME.Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod = Trim(rstAux!cod)
            txtDes = Trim(rstAux!Descripcion)
            
            Select Case Opcion
            Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
            Case 2: SendKeys "{TAB}"
            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub

'''====================================inicio carga datos
Private Sub cmdBuscar_Click()
    Call CARGA_GRID
End Sub
Public Sub CARGA_GRID()

    blSW_Consulta = True
    
    Set gvwIngresoVacaciones.ADORecordset = Nothing
    
    strSQL = "EXEC RH_CONSULTA_TRABAJADORES_PASE_DE_VACACIONES '" & Indice & "','" & fabrica & "','" & Trim(txtTip_Planilla.Text) & _
    "','" & num_corre & _
    "','" & Trim(txtcod_CentroCosto.Text) & _
    "','" & Right(Trim(txtCodTraFnd.Text), 4) & "'"
    
    Set gvwIngresoVacaciones.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Call Configurar_Grid
    
    blSW_Consulta = False

End Sub
    
'''configurar===========================
Public Sub Configurar_Grid()
    
    With gvwIngresoVacaciones
    
        For C = 1 To .Columns.Count
            With .Columns(C)
                '.Caption = UCase(.Caption)
                .HeaderAlignment = jgexAlignCenter
                '.TextAlignment = jgexAlignCenter
            End With
        Next C

        'Dim oFormat As JSFormatStyle

        'Set oFormat = gvwIngresoVacaciones.FormatStyles(7)

        With .Columns("CHK")
             .Caption = Empty
             .Width = 450
        End With
        
        With .Columns("CENTRO_COSTO")
             .Caption = "CENTRO COSTO"
             .Visible = False
        End With
        
        With .Columns("trabajador")
             .Caption = "TRABAJADOR"
             .Visible = False
        End With
        
        With .Columns("CODIGO")
             .Caption = "CODIGO"
             .Width = 800
             .Visible = False
        End With
        
        With .Columns("Periodo")
             .Caption = "PERIODO"
             .Width = 1000
             .TextAlignment = jgexAlignCenter
        End With
        With .Columns("DIAS_VACACIONES")
             .Caption = "DV"
             .Width = 700
        End With
        With .Columns("DIAS_VACACIONES_PAGADAS")
             .Caption = "DVP"
             .Width = 700
        End With
        With .Columns("IMPORTE_VACACIONES_PAGADAS")
             .Caption = "S/.VP"
             .Width = 700
        End With
        With .Columns("DIAS_VACACIONES_POR_PAGAR")
             .Caption = "DVPP"
             .Width = 700
        End With
        With .Columns("DIAS_SIN_PAGO_NO_REG_EN_GP")
             .Caption = "DSNGP"
             .Width = 700
        End With
        
        With .Columns("FECHAINICIO")
             .Caption = "INICIO"
             .Width = 1200
             .TextAlignment = jgexAlignCenter
        End With
        With .Columns("FECHAFIN")
             .Caption = "FIN"
             .Width = 1200
             .TextAlignment = jgexAlignCenter
        End With
        
        With .Columns("DIASASIGNADOS")
             .Caption = "DA"
             .Width = 700
        End With
        
        

        With .Columns("DIAS_DESC_FIS_TOMADO")
             .Caption = "DDFTP"
             .Width = 700
        End With
        With .Columns("DIAS_DESC_POR_TOMAR")
             .Caption = "DDFPT"
             .Width = 700
        End With
        
        
        Dim oGroup01 As GridEX20.JSGroup
        Dim oGroup02 As GridEX20.JSGroup
                
        Set oGroup01 = .Groups.Add(.Columns("CENTRO_COSTO").Index, jgexSortAscending)
        Set oGroup02 = .Groups.Add(.Columns("TRABAJADOR").Index, jgexSortAscending)
        
        .BackColorRowGroup = RGB(239, 235, 222)
        
        If CheckExpandir.Value = Checked Then
            .DefaultGroupMode = jgexDGMExpanded
        Else
            .DefaultGroupMode = jgexDGMCollapsed
        End If

    End With
    
End Sub
Private Sub limpiactrlBus()
    
    txtcod_CentroCosto.Text = ""
    txtDescripcion_CC.Text = ""
    txtCodTraFnd.Text = ""
    txtDesTraFnd.Text = ""

End Sub
'''========selec todos
Private Sub CheckTodos_Click()

    Dim Valor As String
    Dim i As Long
    Dim Rs As ADODB.Recordset
    If CheckTodos.Value = Checked Then
        Valor = "1"
    Else
        Valor = "0"
    End If
    gvwIngresoVacaciones.MoveFirst
    Set Rs = gvwIngresoVacaciones.ADORecordset
    Rs.MoveFirst
    Do While Not Rs.EOF
        Rs("CHK") = Valor
        Rs.MoveNext
    Loop

    Rs.MoveFirst
    Set gvwIngresoVacaciones.ADORecordset = Rs
    
    Call Configurar_Grid
End Sub
'''===============expandir
Private Sub CheckExpandir_Click()
    blSW_Consulta = True
    Dim Rs As ADODB.Recordset
    
    Set Rs = gvwIngresoVacaciones.ADORecordset
    Set gvwIngresoVacaciones.ADORecordset = Rs
    
    Configurar_Grid
    
    blSW_Consulta = False
     
End Sub
Private Sub cmdGuardar_Click()
    Call SALVAR_DATOS
End Sub
'''guardar===============================

Sub SALVAR_DATOS()
    On Error GoTo SALTO_ERROR

    Dim strSQL As String
    Dim oRs As New ADODB.Recordset
    Dim sCodigo As String
    Dim sFechaInicio As String
    Dim sFechafin As String
    Dim sPeriodo As String
    Dim pc As String
    Dim sDiasxPagar As Integer
    
    If Len(Trim(txtCodTraFnd)) = 0 Then Exit Sub
    
    strSQL = "EXEC RH_PLANILLAS_ELIMINA_TAREO_VACACIONES_TRABAJADOR '" & Trim(txtTip_Planilla.Text) & "','" & num_corre & "','" & Mid(txtCodTraFnd.Text, 2, 4) & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    
    pc = ComputerName
    
    gvwIngresoVacaciones.Update
    Set oRs = gvwIngresoVacaciones.ADORecordset
    
    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("CHK").Value) = True Then

            sCodigo = Right(oRs.Fields("CODIGO").Value, 4)
            sFechaInicio = oRs.Fields("fechainicio").Value
            sFechafin = oRs.Fields("fechafin").Value
            sPeriodo = oRs.Fields("periodo").Value
            sDiasxPagar = oRs.Fields("DIAS_VACACIONES_POR_PAGAR").Value

            If Val(sDiasxPagar) > 0 Then
                strSQL = "EXEC RH_INSERTA_VACACIONES_TRABAJADORES '" & Trim(txtTip_Planilla.Text) & _
                                                      "', '" & num_corre & _
                                                      "', '" & fabrica & _
                                                      "', '" & Trim(txtTip_Planilla.Text) & _
                                                      "', '" & sCodigo & _
                                                      "', '" & vusu & _
                                                      "', '" & pc & _
                                                      "', '" & sFechaInicio & _
                                                      "', '" & sFechafin & _
                                                      "', '" & sPeriodo & _
                                                      "', '" & sDiasxPagar & "'"
                                                      
                                                      
                ExecuteSQL cCONNECT, strSQL
            End If
        End If
        
        oRs.MoveNext
    Loop


    MsgBox "Transacion(es) regstradas satisfactoriamente...", vbInformation, Me.Caption
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub




