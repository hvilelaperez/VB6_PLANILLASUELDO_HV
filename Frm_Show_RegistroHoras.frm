VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form Frm_Show_RegistroHoras 
   Caption         =   "Registro De Horas Trabajadas"
   ClientHeight    =   10260
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   ScaleHeight     =   10260
   ScaleWidth      =   12615
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkExpandir 
      BackColor       =   &H80000010&
      Caption         =   "EXPANDIR TODAS"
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
      Left            =   8400
      TabIndex        =   48
      Top             =   1620
      Width           =   1695
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00C0C0C0&
      Height          =   8775
      Left            =   10530
      ScaleHeight     =   8715
      ScaleWidth      =   2025
      TabIndex        =   40
      Top             =   1440
      Width           =   2085
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   1395
         Left            =   120
         TabIndex        =   41
         Top             =   90
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   2461
         Custom          =   $"Frm_Show_RegistroHoras.frx":0000
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1800
         ControlHeigth   =   450
         ControlSeparator=   10
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   5295
         Left            =   120
         TabIndex        =   47
         Top             =   3240
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   9340
         Custom          =   $"Frm_Show_RegistroHoras.frx":00EA
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1800
         ControlHeigth   =   650
         ControlSeparator=   10
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1485
      Left            =   0
      TabIndex        =   20
      Top             =   -60
      Width           =   12615
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   240
         MaxLength       =   4
         TabIndex        =   29
         Top             =   990
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   960
         TabIndex        =   28
         Top             =   990
         Width           =   3105
      End
      Begin VB.TextBox TxtNom_Fabrica 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   27
         Top             =   450
         Width           =   3105
      End
      Begin VB.TextBox Txtcod_Fabrica 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   285
         Left            =   240
         Locked          =   -1  'True
         MaxLength       =   3
         TabIndex        =   26
         Top             =   450
         Width           =   705
      End
      Begin VB.CommandButton cmdBuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&BUSCAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   11520
         Picture         =   "Frm_Show_RegistroHoras.frx":03D4
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   420
         Width           =   1005
      End
      Begin VB.TextBox Txt_Tipo 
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
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   4350
         Locked          =   -1  'True
         TabIndex        =   0
         Top             =   450
         Width           =   495
      End
      Begin VB.TextBox Txt_Planilla 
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
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   4860
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   450
         Width           =   1965
      End
      Begin VB.TextBox Txt_CorrePlanilla 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4350
         TabIndex        =   22
         Top             =   990
         Width           =   2475
      End
      Begin VB.TextBox txtSemana 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   8010
         TabIndex        =   1
         Top             =   990
         Width           =   420
      End
      Begin VB.TextBox txtAnhioSem 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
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
         Left            =   7140
         TabIndex        =   21
         Top             =   990
         Width           =   720
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   7140
         TabIndex        =   36
         Top             =   450
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MMM yyyy"
         Format          =   30343171
         CurrentDate     =   38775
      End
      Begin VB.Label lblPeriodoMes 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   8520
         TabIndex        =   45
         Top             =   450
         Width           =   2610
      End
      Begin VB.Label Label14 
         BorderStyle     =   1  'Fixed Single
         Height          =   1185
         Left            =   6975
         TabIndex        =   39
         Top             =   240
         Width           =   45
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "TIPO PLANILLA"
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
         Left            =   4350
         TabIndex        =   38
         Top             =   255
         Width           =   1230
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "AÑO-MES"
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
         Left            =   7140
         TabIndex        =   37
         Top             =   255
         Width           =   705
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "CLASE PLANILLA"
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
         Left            =   4350
         TabIndex        =   35
         Top             =   795
         Width           =   1320
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "AÑO-SEMANA"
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
         Left            =   7140
         TabIndex        =   34
         Top             =   795
         Width           =   1050
      End
      Begin VB.Label Label13 
         BorderStyle     =   1  'Fixed Single
         Height          =   1185
         Left            =   11300
         TabIndex        =   33
         Top             =   240
         Width           =   45
      End
      Begin VB.Label Label12 
         BorderStyle     =   1  'Fixed Single
         Height          =   1185
         Left            =   4200
         TabIndex        =   32
         Top             =   240
         Width           =   45
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "TRABAJADOR"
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
         TabIndex        =   31
         Top             =   795
         Width           =   1065
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "FABRICA"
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
         TabIndex        =   30
         Top             =   255
         Width           =   705
      End
      Begin VB.Label lblPeriodoSemana 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   8520
         TabIndex        =   24
         Top             =   990
         Width           =   2610
      End
      Begin VB.Label Label19 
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
         Left            =   7860
         TabIndex        =   46
         Top             =   930
         Width           =   135
      End
   End
   Begin VB.Frame Fra_Horas 
      BorderStyle     =   0  'None
      Caption         =   "Modificar Horas"
      Height          =   3735
      Left            =   3450
      TabIndex        =   2
      Top             =   3263
      Visible         =   0   'False
      Width           =   5715
      Begin VB.TextBox Txt_Codigo 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   4350
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   120
         Width           =   1095
      End
      Begin VB.TextBox Txt_Paterno 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   285
         Left            =   1560
         TabIndex        =   7
         Top             =   930
         Width           =   3855
      End
      Begin VB.TextBox Txt_materno 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   285
         Left            =   1560
         TabIndex        =   6
         Top             =   1260
         Width           =   3855
      End
      Begin VB.TextBox Txt_nombres 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   285
         Left            =   1560
         TabIndex        =   5
         Top             =   1590
         Width           =   3855
      End
      Begin VB.TextBox Txt_Cantidad 
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Text            =   "0"
         Top             =   2010
         Width           =   795
      End
      Begin VB.TextBox Txt_Concepto 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Top             =   600
         Width           =   795
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   420
         Left            =   3090
         TabIndex        =   9
         Top             =   3150
         Width           =   2370
         _ExtentX        =   4180
         _ExtentY        =   741
         Custom          =   $"Frm_Show_RegistroHoras.frx":04D6
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   400
         ControlSeparator=   10
      End
      Begin MSComCtl2.DTPicker dtpFechaInicio 
         Height          =   330
         Left            =   1560
         TabIndex        =   10
         Top             =   2325
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         Format          =   30343168
         CurrentDate     =   39107
      End
      Begin MSComCtl2.DTPicker dtpFechaFin 
         Height          =   330
         Left            =   1560
         TabIndex        =   11
         Top             =   2670
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         Format          =   30343168
         CurrentDate     =   39107
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   3705
         Left            =   30
         Top             =   30
         Width           =   5685
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "CODIGO DEL TRABAJADOR"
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
         Left            =   2220
         TabIndex        =   44
         Top             =   210
         Width           =   2055
      End
      Begin VB.Label Label16 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   270
         TabIndex        =   43
         Top             =   480
         Width           =   5205
      End
      Begin VB.Label Label15 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   270
         TabIndex        =   42
         Top             =   3090
         Width           =   5205
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   18
         Top             =   645
         Width           =   690
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Paterno"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   17
         Top             =   975
         Width           =   1170
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Materno"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   16
         Top             =   1305
         Width           =   1200
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Nombres"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   15
         Top             =   1635
         Width           =   630
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Cantidad"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   14
         Top             =   2055
         Width           =   645
      End
      Begin VB.Label lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Inicio"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   13
         Top             =   2393
         Width           =   855
      End
      Begin VB.Label lbl2 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Fin"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   12
         Top             =   2738
         Width           =   690
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   8775
      Left            =   0
      TabIndex        =   19
      Top             =   1440
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   15478
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      RowHeight       =   20
      AllowEdit       =   0   'False
      HeaderFontName  =   "Verdana"
      HeaderFontBold  =   -1  'True
      HeaderFontSize  =   6.75
      HeaderFontWeight=   700
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   270
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Show_RegistroHoras.frx":0569
      Column(2)       =   "Frm_Show_RegistroHoras.frx":0631
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Show_RegistroHoras.frx":06D5
      FormatStyle(2)  =   "Frm_Show_RegistroHoras.frx":07FD
      FormatStyle(3)  =   "Frm_Show_RegistroHoras.frx":08AD
      FormatStyle(4)  =   "Frm_Show_RegistroHoras.frx":0961
      FormatStyle(5)  =   "Frm_Show_RegistroHoras.frx":0A39
      FormatStyle(6)  =   "Frm_Show_RegistroHoras.frx":0AF1
      ImageCount      =   0
      PrinterProperties=   "Frm_Show_RegistroHoras.frx":0BD1
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   90
      Top             =   10800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Show_RegistroHoras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public sAccion As String
Public TipoAdd As String
Public sPeriodo As Integer


Private strSQL As String



Private Sub Form_Load()
    Dim sSeguridad  As String
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt2.FunctionsUser = sSeguridad

    Dim sSeguridad1  As String
    sSeguridad1 = get_botones1(Me, vper, vemp, Me.Name)

    FunctButt3.FunctionsUser = sSeguridad
    DTPicker1.Value = Date
    
    strSQL = "SELECT COD_FABRICA FROM TG_FABRICA"
    Txtcod_Fabrica.Text = DevuelveCampo(strSQL, cCONNECT)
    
    strSQL = "SELECT UPPER(NOM_FABRICA) FROM TG_FABRICA"
    TxtNom_Fabrica.Text = DevuelveCampo(strSQL, cCONNECT)
End Sub

Private Sub Txt_CorrePlanilla_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        Call Me.BUSCAPLANILLA
        Select Case Txt_Tipo
            Case "E": DTPicker1.SetFocus
            Case "O": txtAnhioSem.SetFocus
        End Select
  End If
End Sub

Private Sub DTPicker1_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode = 13 Then
        KeyAscii = 0
        Txt_CorrePlanilla.SetFocus
    End If
End Sub

Private Sub DTPicker1_CloseUp()
    Call OBTIENE_PERIODO_MES
    cmdBuscar.SetFocus
End Sub

Private Sub cmdBuscar_Click()
    GridEX1.ClearFields
    Call mostrar
    chkExpandir.Value = 0
End Sub

Private Sub chkExpandir_Click()
    If GridEX1.RowCount = 0 Then Exit Sub
    With GridEX1
        Select Case CBool(chkExpandir.Value)
            Case True: .ExpandAll
            Case False: .CollapseAll
        End Select
        If .RowCount > 0 Then
            .Row = -1
            .Col = .Columns.Count - 1
        End If
    End With
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    On Error GoTo SALTO_ERROR
    
    If ActionName = "IMPRIMIR" Then
        If GridEX1.RowCount = 0 Then Exit Sub
        Call Reporte
        Exit Sub
    End If
    If ActionName = "SALIR" Then
        Unload Me
    End If
    
    If ActionName <> "IMPRIMIR" Then
        strSQL = "select dbo.RH_VALIDA_STATUS_PLANILLA('" & Txtcod_Fabrica.Text & _
                                                   "', '" & Txt_Tipo.Text & _
                                                   "', '" & Txt_CorrePlanilla.Tag & "')"
    End If
    If DevuelveCampo(strSQL, cCONNECT) <> "P" Then
        MsgBox "ESTADO DE LA PLANILLA NO PROCEDE...", vbExclamation, Me.Caption
        Exit Sub
    End If
    
    Select Case ActionName
        Case "PROCESAR"
            If Txt_Tipo = "O" Then
                sPeriodo = DevuelveCampo("select dbo.Rh_Encuentra_Peridos('" & txtAnhioSem & "','" & txtSemana & "')", cCONNECT)
                Call Procesar_Cotton
            Else
                Call Procesar
            End If
            
        Case "DESCANSO"
            Call Descanso_Medico
        Case "FERIADO"
            Call FERIADO
        Case "PASESUBSIDIOS"
            Call PaseHorasSubsidios
        Case "HORASISPROP"
            Call PaseHorasPropias
        Case "CARGAASIST"
            Call CargarAsistencia
    End Select
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            If Txt_Tipo = "" Then
                MsgBox "Debe Ingresar El Tipo Planilla ", vbCritical, "Sistema De Planillas"
                Exit Sub
            End If
            If Txt_CorrePlanilla = "" Then
                MsgBox "Debe Ingresar La Clase Planilla ", vbCritical, "Sistema De Planillas"
                Exit Sub
            End If
            
            Frm_Adicionar_Horas.Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
            Frm_Adicionar_Horas.Stip_Planilla = GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index)
            Frm_Adicionar_Horas.TxtTip_Trabajador = GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index)
            Frm_Adicionar_Horas.Txtcod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            
            If GridEX1.RowCount = 0 Then
                Frm_Adicionar_Horas.Txtcod_Fabrica = Txtcod_Fabrica
                Frm_Adicionar_Horas.TxtTip_Trabajador = Txt_Tipo
                Frm_Adicionar_Horas.Stip_Planilla = Txt_Tipo
                Frm_Adicionar_Horas.Snum_corre_planilla = Txt_CorrePlanilla.Tag
                Frm_Adicionar_Horas.TxtCod_Trabajador = TxtCod_Trabajador
                Frm_Adicionar_Horas.TxtNom_Trabajador = TxtNom_Trabajador
            End If
        
            If GridEX1.RowCount <> 0 Then
                Frm_Adicionar_Horas.Txtcod_Fabrica = Txtcod_Fabrica
                Frm_Adicionar_Horas.TxtTip_Trabajador = Txt_Tipo
                Frm_Adicionar_Horas.Stip_Planilla = Txt_Tipo
                Frm_Adicionar_Horas.Snum_corre_planilla = Txt_CorrePlanilla.Tag
                Frm_Adicionar_Horas.TxtCod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("codigo").Index), 4)
                Frm_Adicionar_Horas.TxtNom_Trabajador = RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)) + " " + RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)) + " " + RTrim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
            End If
    
            Frm_Adicionar_Horas.Show 1
            mostrar
    
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Fra_Horas.Visible = True
            Txt_Codigo = GridEX1.Value(GridEX1.Columns("Codigo").Index)
            Txt_Concepto = GridEX1.Value(GridEX1.Columns("Cod_ConcepAsist").Index)
            Txt_Paterno = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
            Txt_Materno = GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)
            Txt_Nombres = GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
  
    
            If IsNull(GridEX1.Value(GridEX1.Columns("Fec_Inicio").Index)) Then
                dtpFechaInicio.Value = ""
            Else
                dtpFechaInicio.Value = GridEX1.Value(GridEX1.Columns("Fec_inicio").Index)
            End If
    
            If IsNull(GridEX1.Value(GridEX1.Columns("Fec_Final").Index)) Then
                dtpFechaFin.Value = ""
            Else
                dtpFechaFin.Value = GridEX1.Value(GridEX1.Columns("Fec_Final").Index)
            End If
  
            Txt_Cantidad = GridEX1.Value(GridEX1.Columns("Cantidad").Index)
            sAccion = "U"
            Txt_Cantidad.SetFocus
            
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            sAccion = "D"
            sTit = "Eliminar Este Concepto del Trabajador"
            If MsgBox("Desea Eliminar Concepto Trabajador...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
            Call Grabar
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            Fra_Horas.Visible = False
            Grabar
        Case "CANCELAR"
            Fra_Horas.Visible = False
    End Select
End Sub

Private Sub Txt_Cantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        FunctButt4.SetFocus
    Else
        Call SoloNumeros(Txt_Cantidad, KeyAscii, True, 2)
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
'        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
'        Else
'            Call Me.BUSCA_TIPTRABAJADOR(1)
'        End If
        
        DTPicker1.Value = Date
        txtAnhioSem.Text = Empty
        txtSemana.Text = Empty
        
        DTPicker1.Enabled = False
        txtAnhioSem.Enabled = False
        txtSemana.Enabled = False
        
        lblPeriodoMes.Caption = Empty
        lblPeriodoMes.Caption = Empty
        
        txtAnhioSem.BackColor = &H8000000F
        txtSemana.BackColor = &H8000000F
        Select Case UCase(Trim(Txt_Tipo))
            Case "E"
                DTPicker1.Enabled = True
                Call OBTIENE_PERIODO_MES
            Case "O"
                txtAnhioSem.Enabled = True
                txtSemana.Enabled = True
                
                txtAnhioSem.BackColor = vbWhite
                txtSemana.BackColor = vbWhite
        End Select
  End If
End Sub


Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        txtSemana.SetFocus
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
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
        KeyAscii = 0
        cmdBuscar.SetFocus
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

'**********************************************************************************************************************************************************************************************************************
'==> PROCEDIMIENTOS : BOTONES EXTREMO INFERIOR
'**********************************************************************************************************************************************************************************************************************
Sub CargarAsistencia()
    On Error GoTo errGrabar
    strSQL = "EXEC RH_CARGA_ASISTENCIA_HORAS_SEMANALES '" & Txtcod_Fabrica.Text & _
                                                    "','" & Txt_Tipo & _
                                                    "','" & Txt_CorrePlanilla.Tag & _
                                                    "','" & vusu & "'"
    If (MsgBox("Esta seguro que desea cargar la Asistencia", vbQuestion + vbYesNo, Me.Caption)) = vbYes Then
        ExecuteCommandSQL cCONNECT, strSQL
        Call MsgBox("Se cargo correctamente", vbInformation, Me.Caption)
    End If
    Exit Sub
    
errGrabar:
    MsgBox Err.Description, vbCritical, "Cargar"
End Sub

Sub PaseHorasPropias()
    Dim SQL As String
    On Error GoTo hand

    SQL = "Rh_Genere_Pase_Horas_Standard_01 '" & txtAnhioSem.Text & _
                                         "','" & txtSemana.Text & _
                                         "','" & Txtcod_Fabrica.Text & _
                                         "','" & Left(Txt_CorrePlanilla.Text, 2) & "'"
    Call ExecuteSQL(cCONNECT, SQL)
    Call cmdBuscar_Click
    MsgBox "Termino Con Exito El Proceso", vbInformation, Me.Caption
    Exit Sub
    
hand:
    SALVAR_CABECERA = False
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Sub PaseHorasSubsidios()
    Dim SQL As String
    On Error GoTo hand
    
    SQL = "RH_PASE_HORAS_SUBSIDIOS '" & Txtcod_Fabrica.Text & _
                                "','" & Txt_Tipo & _
                                "','" & Txt_CorrePlanilla.Tag & "'"
    Call ExecuteSQL(cCONNECT, SQL)
    Call cmdBuscar_Click
    MsgBox "Termino Con Exito El Proceso", vbInformation, Me.Caption
    Exit Sub
    
hand:
    SALVAR_CABECERA = False
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Sub Procesar()
    Dim SQL As String
    On Error GoTo hand


    SQL = "EXEC Rh_Genere_Pase_Horas_Standard_01_Empleados '" & Format(DTPicker1, "yyyy") & _
                                                        "','" & Format(DTPicker1, "mm") & _
                                                        "','" & "001" & _
                                                        "','" & Left(Txt_CorrePlanilla, 2) & "'"
    Call ExecuteSQL(cCONNECT, SQL)
    Call cmdBuscar_Click
    MsgBox "Termino EL Pase De Horas", vbInformation, Me.Caption
    Exit Sub

hand:
    SALVAR_CABECERA = False
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Sub Descanso_Medico()
    Dim SQL As String
    On Error GoTo hand
 
    SQL = "EXEC RH_PASE_HORAS_DESCANSOS_MEDICOS '" & Txtcod_Fabrica.Text & "','" & Txt_Tipo & "','" & Txt_CorrePlanilla.Tag & "'"
    Call ExecuteSQL(cCONNECT, SQL)
    Call cmdBuscar_Click
    MsgBox "Termino Con Exito El Proceso", vbInformation, Me.Caption
    Exit Sub
    
hand:
    SALVAR_CABECERA = False
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub


Sub FERIADO()
    Dim SQL As String
    On Error GoTo hand

    SQL = "EXEC RH_GENERA_FERIADO_COTTON '" & Txtcod_Fabrica & "','" & Txt_CorrePlanilla.Tag & "','" & Txt_Tipo & "'"
    Call ExecuteSQL(cCONNECT, SQL)
    Call cmdBuscar_Click
    MsgBox "Termino Con Exito El Proceso", vbInformation, "Sistema De Planillas"
    Exit Sub
    
hand:
    SALVAR_CABECERA = False
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub


Sub Reporte()
    On Error GoTo ErrorImpresion
    Dim oo As Object
    
    Dim SFECHA As String
    Dim SQLHORAS As String
    Dim SQLHORAS1 As String
    Dim sTipoPlanilla As String

    SQLHORAS = "rh_sm_muestra_Conceptos_Horas '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Txt_CorrePlanilla.Tag & "'"
    SQLHORAS1 = "Rh_sm_muestra_Horas_Procesadas '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Txt_CorrePlanilla.Tag & "'"

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rh_Horas_Consistencia.XLT"
           
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", SQLHORAS, SQLHORAS1, txtAnhioSem + "-" + txtSemana, Txt_CorrePlanilla, cCONNECT
    Set oo = Nothing
    Exit Sub
    
ErrorImpresion:
    Set oo = Nothing
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Sub Procesar_Cotton()
    Dim SQL As String
    On Error GoTo hand
    
    Call Procesar_Cotton_Horas
    Exit Sub
    
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Conceptos"
End Sub

Sub Procesar_Cotton_Horas()
    Dim SQL As String
    On Error GoTo hand

    SQL = "EXEC Rh_Genere_Pase_Horas_Standard_01 '" & txtAnhioSem & "','" & txtSemana & "','" & Txtcod_Fabrica & "','04'"
    Call ExecuteSQL(cCONNECT, SQL)
    mostrar
 
    MsgBox "Termino Con Exito El Pase De Horas...", vbInformation, "Sistema De Planillas"
    Exit Sub
    
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Conceptos"
End Sub

'**********************************************************************************************************************************************************************************************************************
'==> OTROS PROCEDIMIENTOS
'**********************************************************************************************************************************************************************************************************************
Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
    On Error GoTo hand
    Select Case Tipo
        Case 1:
            strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Trim(Me.Txtcod_Fabrica) & "'"
            Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim RS As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Trim(Me.Txtcod_Fabrica) & "' ORDER BY Descripción"
            Else
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where  cod_fabrica='" & Trim(Me.Txtcod_Fabrica) & "' ORDER BY Descripción"
            End If
                    
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                Me.Txt_Tipo = Trim(Codigo)
                Me.Txt_Planilla = Trim(Descripcion)
            End If
            Set oTipo = Nothing
            Set RS = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    Txt_CorrePlanilla.SetFocus
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Public Sub BUSCAPLANILLA()
    On Error GoTo hand
    
    Dim oTipo As New frmBusqGeneral
    Dim RS As New ADODB.Recordset
    Dim sAno As String
    Dim SMES As String
    
    If Txt_Tipo = "O" Then
        SMES = txtSemana
        sAno = txtAnhioSem
    Else
        SMES = Format(DTPicker1, "mm")
        sAno = Format(DTPicker1, "yyyy")
    End If

    Set oTipo.oParent = Me
    oTipo.sQuery = "RH_Sm_Muestra_Planillas '" & Txtcod_Fabrica & "', '" & Txt_Tipo & "','" & sAno & "','" & SMES & "'"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
       Me.Txt_CorrePlanilla.Tag = Trim(Codigo)
       Me.Txt_CorrePlanilla = Trim(Descripcion)
    End If
    Set oTipo = Nothing
    Set RS = Nothing
    Codigo = ""
    Descripcion = ""
    Exit Sub
    
hand:
    MsgBox Err.Description, vbCritical, "BUSCAPLANILLA"
End Sub

Sub mostrar()
    Dim strSQL As String
    
    On Error GoTo Fin
   
    strSQL = "EXEC RH_Sm_Muestra_Horas_Planilla '" & Txt_Tipo & _
                                             "','" & Txt_CorrePlanilla.Tag & _
                                             "','" & Txtcod_Fabrica & _
                                             "','" & Txt_Tipo & _
                                             "','" & TxtCod_Trabajador & _
                                             "','" & vusu & "'"
    Cadena = strSQL
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Dim c As Integer
        
    'GridEX1.FrozenColumns = 6
    With GridEX1
        .Columns("Cod_Fabrica").Width = 0
        .Columns("Tip_Trabajador").Width = 0
        .Columns("Cod_Trabajador").Width = 0
        .Columns("Tip_Planilla").Width = 0
        .Columns("Num_Corre_Planilla").Width = 0
        
        .Columns("Apellido_Paterno").Width = 0
        .Columns("Apellido_Materno").Width = 0
        .Columns("Nombre_Trabajador").Width = 0
        
        
        .Columns("CODIGO").Visible = False
        .Columns("TRABAJADOR").Visible = False
        .Columns("CONCEPTO").Visible = False
        
        .Columns("Fec_Inicio").Visible = False
        .Columns("Fec_Final").Visible = False
        
        .Columns("Fec_Inicio").Visible = False
        .Columns("Fec_Final").Visible = False
        
        .Columns("Cod_CenCost").Visible = False
        .Columns("Des_CenCost").Visible = False
        .Columns("CENTRO_COSTO").Visible = False
        
        For c = 1 To .Columns.Count
            .Columns(c).HeaderAlignment = jgexAlignCenter
            .Columns(c).TextAlignment = jgexAlignCenter
        Next c
        
        With .Columns("COD_ConcepAsist")
            .Caption = Empty
            .Width = 600
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("DESCRIPCION")
            .Caption = "CONCEPTO DE CONTROL DE ASISTENCIA"
            .Width = 4000
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("Cantidad")
            .Caption = "HORAS"
            .Width = 1000
            .TextAlignment = jgexAlignRight
        End With
        
        Dim oGroup01 As GridEX20.JSGroup
        Dim oGroup02 As GridEX20.JSGroup
        
        Set oGroup01 = .Groups.Add(.Columns("CENTRO_COSTO").Index, jgexSortAscending)
        Set oGroup02 = .Groups.Add(.Columns("TRABAJADOR").Index, jgexSortAscending)
        
        .BackColorRowGroup = &H8000000F '&HFCFCFC
        .DefaultGroupMode = jgexDGMCollapsed
        .ForeColorRowGroup = vbBlue
        If .RowCount > 0 Then
            .Row = -1
            .Col = .Columns.Count - 1
        End If
        Dim colHORAS As JSColumn
        
        GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
        Set colHORAS = GridEX1.Columns("CANTIDAD")
        With colHORAS
            .AggregateFunction = jgexSum
            .TotalRowPrefix = ""
        End With
        
        .SetFocus
    End With
    Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Sub Grabar()
    Dim sRows As Integer
    On Error GoTo hand
    
    If Txt_Cantidad = 0 And sAccion = "U" Then
        MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
        Txt_Cantidad.SetFocus
        Exit Sub
    End If
    
    strSQL = "EXEC RH_UP_MAN_REGISTRO_HORAS '" & sAccion & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Cod_ConcepAsist").Index) & _
                                         "','" & Txt_Cantidad & _
                                         "','" & vusu & _
                                         "','" & FixNulos(dtpFechaInicio.Value, vbString) & _
                                         "','" & FixNulos(dtpFechaFin.Value, vbString) & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    Call cmdBuscar_Click
    Exit Sub
    
hand:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub BUSCATRABAJADOR(Tipo As Integer)
    Dim oTipo As New frmBusqGeneral3
    Dim RS As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & Txt_Tipo.Text & "' AND cod_fabrica='" & Txtcod_Fabrica & "'"
    ElseIf Tipo = 2 Then
        oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & Txt_Tipo.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' AND cod_fabrica='" & Txtcod_Fabrica & "'"
    Else
        oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' AND cod_fabrica='" & Txtcod_Fabrica & "'"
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
        Txt_Tipo.Text = Codigo
        TxtCod_Trabajador.Text = Descripcion
        TxtNom_Trabajador.Text = TipoAdd
        
        Codigo = "": Descripcion = "": TipoAdd = ""
    End If
    
    Unload oTipo
    Set oTipo = Nothing
    Set RS = Nothing
End Sub

Private Sub BuscaFabrica(opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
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
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub BUSCA_SEMANA(Tipo As Integer)
    Select Case Tipo
        Case 1:
            strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
            lblPeriodoSemana.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim RS As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
            Else
                oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
            End If
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                Me.txtSemana.Text = Trim(Codigo)
                Me.lblPeriodoSemana.Caption = Trim(Descripcion)
                Codigo = "": Descripcion = ""
            End If
            Set oTipo = Nothing
            Set RS = Nothing
    End Select
End Sub

Private Sub OBTIENE_PERIODO_MES()
'    Dim sMesAnterior As String
'    Dim sMesActual As String
'    Dim SANO As String
'
'    sMesActual = Right("00" & CStr(Month(DTPicker1.Value)), 2)
'
'    SANO = CStr(Year(DTPicker1.Value))
'    If Month(DTPicker1.Value) = 1 Then
'        sMesAnterior = "12"
'        SANO = CStr(Year(DTPicker1.Value) - 1)
'    Else
'        sMesAnterior = Right("00" & CStr(Month(DTPicker1.Value) - 1), 2)
'    End If
'
'    lblPeriodoMes.Caption = "25/" & sMesAnterior & "/" & SANO
'    lblPeriodoMes.Caption = lblPeriodoMes.Caption & " - " & "24/" & sMesActual & "/" & CStr(Year(DTPicker1.Value))
    
    Dim sMesActual As String
    Dim sAno As String

    sAno = CStr(Year(DTPicker1.Value))
    sMesActual = Right("00" & CStr(Month(DTPicker1.Value)), 2)
    
    strSQL = "SELECT PERIODO = DBO.RH_DEVUELVE_PERIODO_PLANILLA_EMPLEADOS_HORAS_MES('" & sAno & "','" & sMesActual & "')"
    lblPeriodoMes.Caption = DevuelveCampo(strSQL, cCONNECT)
End Sub
