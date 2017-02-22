VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "numbox.ocx"
Begin VB.Form Frm_MantenimientoFamiliar 
   Caption         =   "Mantenimiento De Asignacion Familiar"
   ClientHeight    =   10530
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9945
   LinkTopic       =   "Form1"
   ScaleHeight     =   10530
   ScaleWidth      =   9945
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   9555
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   9945
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   795
         Left            =   120
         TabIndex        =   86
         Top             =   120
         Width           =   9705
         Begin VB.TextBox Txt_Codigo_Trabajador 
            Appearance      =   0  'Flat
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
            Left            =   1830
            TabIndex        =   88
            Top             =   150
            Width           =   975
         End
         Begin VB.TextBox Txt_Trabajador 
            Appearance      =   0  'Flat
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
            Left            =   1830
            TabIndex        =   87
            Top             =   450
            Width           =   7800
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Codigo"
            Height          =   195
            Left            =   120
            TabIndex        =   90
            Top             =   180
            Width           =   495
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador"
            Height          =   195
            Left            =   120
            TabIndex        =   89
            Top             =   510
            Width           =   765
         End
      End
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   615
         Left            =   120
         TabIndex        =   81
         Top             =   8790
         Width           =   9675
         Begin VB.CheckBox Check1 
            Caption         =   "Trabaja Empresa"
            Height          =   255
            Left            =   120
            TabIndex        =   85
            Top             =   300
            Width           =   1815
         End
         Begin VB.CheckBox Chk_Pdt 
            Caption         =   "Autorizado PDT"
            Height          =   255
            Left            =   2190
            TabIndex        =   84
            Top             =   300
            Width           =   2175
         End
         Begin VB.CheckBox Check3 
            Caption         =   "Autorizado Por Gerencia"
            Height          =   255
            Left            =   4410
            TabIndex        =   83
            Top             =   300
            Width           =   2175
         End
         Begin VB.CheckBox Check2 
            Caption         =   "Depende De Usted"
            Height          =   255
            Left            =   7410
            TabIndex        =   82
            Top             =   300
            Width           =   1815
         End
      End
      Begin VB.Frame frDomicilio 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2085
         Left            =   120
         TabIndex        =   61
         Top             =   6690
         Width           =   9675
         Begin VB.TextBox txtrefe 
            Height          =   300
            Left            =   1680
            TabIndex        =   72
            Top             =   1320
            Width           =   4935
         End
         Begin VB.TextBox txtdesubidomicilio 
            Height          =   300
            Left            =   2790
            TabIndex        =   71
            Top             =   1680
            Width           =   3810
         End
         Begin VB.TextBox txtubiDomicilio 
            Height          =   300
            Left            =   1680
            TabIndex        =   70
            Top             =   1680
            Width           =   1080
         End
         Begin VB.TextBox txtnomzona 
            Height          =   300
            Left            =   5670
            TabIndex        =   69
            Top             =   955
            Width           =   3855
         End
         Begin VB.TextBox txtCodZona 
            Height          =   285
            Left            =   1680
            TabIndex        =   68
            Top             =   955
            Width           =   615
         End
         Begin VB.TextBox txtDescZona 
            Height          =   285
            Left            =   2280
            TabIndex        =   67
            Top             =   955
            Width           =   2025
         End
         Begin VB.TextBox TxtInt 
            Height          =   300
            Left            =   5670
            TabIndex        =   66
            Top             =   580
            Width           =   3870
         End
         Begin VB.TextBox txtNumVia 
            Height          =   300
            Left            =   1680
            TabIndex        =   65
            Top             =   580
            Width           =   2640
         End
         Begin VB.TextBox txtVia 
            Height          =   300
            Left            =   5670
            TabIndex        =   64
            Top             =   240
            Width           =   3870
         End
         Begin VB.TextBox TxtCodTipVia 
            Height          =   300
            Left            =   1680
            TabIndex        =   63
            Top             =   240
            Width           =   615
         End
         Begin VB.TextBox TxtDescTipVia 
            Height          =   300
            Left            =   2280
            TabIndex        =   62
            Top             =   240
            Width           =   2055
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            Caption         =   "Referencia"
            Height          =   195
            Left            =   120
            TabIndex        =   80
            Top             =   1380
            Width           =   1335
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            Caption         =   "Ubigeo del Domicilio"
            Height          =   195
            Left            =   120
            TabIndex        =   79
            Top             =   1770
            Width           =   1515
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            Caption         =   "Nombre de Zona"
            Height          =   195
            Left            =   4470
            TabIndex        =   78
            Top             =   1020
            Width           =   1200
         End
         Begin VB.Label Label23 
            Caption         =   "Tipo de Zona"
            Height          =   255
            Left            =   120
            TabIndex        =   77
            Top             =   990
            Width           =   1335
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "Núm. de Interior"
            Height          =   195
            Left            =   4470
            TabIndex        =   76
            Top             =   645
            Width           =   1125
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "Núm. de Vía"
            Height          =   195
            Left            =   120
            TabIndex        =   75
            Top             =   600
            Width           =   900
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Nombre de Vía "
            Height          =   195
            Left            =   4470
            TabIndex        =   74
            Top             =   270
            Width           =   1125
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Vía"
            Height          =   195
            Left            =   120
            TabIndex        =   73
            Top             =   240
            Width           =   840
         End
      End
      Begin VB.Frame frmtipoPaternidad 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   120
         TabIndex        =   54
         Top             =   1920
         Visible         =   0   'False
         Width           =   9705
         Begin VB.OptionButton opt1 
            Caption         =   "Escritura Pública"
            Height          =   255
            Left            =   120
            TabIndex        =   58
            Top             =   510
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.OptionButton opt2 
            Caption         =   "Testamento"
            Height          =   255
            Left            =   2130
            TabIndex        =   57
            Top             =   510
            Width           =   1605
         End
         Begin VB.OptionButton opt5 
            Caption         =   "Sentencia de declaratoria de paternidad"
            Height          =   255
            Left            =   4020
            TabIndex        =   56
            Top             =   510
            Width           =   4335
         End
         Begin VB.TextBox txttipDicPat 
            Height          =   300
            Left            =   3030
            TabIndex        =   55
            Top             =   795
            Width           =   2580
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Documento que acredita la Paternidad :  "
            Height          =   195
            Left            =   120
            TabIndex        =   60
            Top             =   180
            Visible         =   0   'False
            Width           =   3495
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            Caption         =   "Documento que acredita la paternidad : "
            Height          =   195
            Left            =   150
            TabIndex        =   59
            Top             =   840
            Width           =   2850
         End
      End
      Begin VB.Frame Frame7 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   1005
         Left            =   120
         TabIndex        =   40
         Top             =   900
         Width           =   9705
         Begin VB.Frame Frame5 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   420
            Left            =   90
            TabIndex        =   47
            Top             =   120
            Width           =   3180
            Begin VB.OptionButton optestado 
               Caption         =   "Activo"
               Height          =   240
               Index           =   0
               Left            =   990
               TabIndex        =   49
               Top             =   150
               Value           =   -1  'True
               Width           =   855
            End
            Begin VB.OptionButton optestado 
               Caption         =   "Inactivo"
               Height          =   240
               Index           =   1
               Left            =   1980
               TabIndex        =   48
               Top             =   150
               Width           =   960
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Estado"
               Height          =   195
               Left            =   180
               TabIndex        =   50
               Top             =   135
               Width           =   495
            End
         End
         Begin VB.TextBox txtcodbaja 
            Height          =   300
            Left            =   4500
            TabIndex        =   46
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox txtdescbaja 
            Height          =   300
            Left            =   5130
            TabIndex        =   45
            Top             =   240
            Visible         =   0   'False
            Width           =   4515
         End
         Begin VB.TextBox txttipo2 
            Height          =   285
            Left            =   3120
            TabIndex        =   44
            Top             =   630
            Width           =   615
         End
         Begin VB.TextBox Txt_Destipo 
            Height          =   285
            Left            =   1050
            TabIndex        =   43
            Top             =   630
            Width           =   2055
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   450
            TabIndex        =   42
            Top             =   630
            Width           =   615
         End
         Begin VB.TextBox txtcartamedica 
            Height          =   285
            Left            =   5760
            TabIndex        =   41
            Top             =   600
            Visible         =   0   'False
            Width           =   3885
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Motivo de Baja"
            Height          =   195
            Left            =   3390
            TabIndex        =   53
            Top             =   270
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tipo"
            Height          =   195
            Left            =   90
            TabIndex        =   52
            Top             =   660
            Width           =   585
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   " Carta de Atención Médica"
            Height          =   195
            Left            =   3780
            TabIndex        =   51
            Top             =   660
            Visible         =   0   'False
            Width           =   1890
         End
      End
      Begin VB.Frame Frame8 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2925
         Left            =   120
         TabIndex        =   12
         Top             =   2400
         Width           =   9705
         Begin VB.TextBox txtNumDocVincFam 
            Height          =   300
            Left            =   7290
            TabIndex        =   99
            Top             =   240
            Width           =   2370
         End
         Begin VB.TextBox txtCodTipDocVinFam 
            Height          =   285
            Left            =   1710
            TabIndex        =   98
            Top             =   240
            Width           =   615
         End
         Begin VB.TextBox txtDesTipDocVinFam 
            Height          =   285
            Left            =   2310
            TabIndex        =   97
            Top             =   240
            Width           =   3255
         End
         Begin VB.TextBox txtPartidaMatri 
            Height          =   300
            Left            =   7290
            TabIndex        =   94
            Top             =   600
            Visible         =   0   'False
            Width           =   2370
         End
         Begin VB.CheckBox chkVive 
            Caption         =   "Esta Vivo(a)"
            Height          =   255
            Left            =   1980
            TabIndex        =   29
            Top             =   2580
            Width           =   1335
         End
         Begin VB.Frame Frame4 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   420
            Left            =   3330
            TabIndex        =   25
            Top             =   1680
            Width           =   4275
            Begin VB.OptionButton optsexo 
               Caption         =   "Femenino"
               Height          =   240
               Index           =   1
               Left            =   2175
               TabIndex        =   27
               Top             =   150
               Width           =   1560
            End
            Begin VB.OptionButton optsexo 
               Caption         =   "Masculino"
               Height          =   240
               Index           =   0
               Left            =   765
               TabIndex        =   26
               Top             =   165
               Value           =   -1  'True
               Width           =   1080
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "Sexo"
               Height          =   195
               Left            =   120
               TabIndex        =   28
               Top             =   165
               Width           =   360
            End
         End
         Begin VB.TextBox txtdoc2 
            Height          =   285
            Left            =   7950
            TabIndex        =   24
            Top             =   1350
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.CheckBox Check4 
            Caption         =   "Resolución Electoral"
            Height          =   255
            Left            =   45
            TabIndex        =   23
            Top             =   2580
            Width           =   1815
         End
         Begin VB.TextBox txtapell_mat 
            Height          =   300
            Left            =   5565
            TabIndex        =   22
            Top             =   975
            Width           =   2370
         End
         Begin VB.TextBox txtapell_pat 
            Height          =   300
            Left            =   1725
            TabIndex        =   21
            Top             =   960
            Width           =   2370
         End
         Begin VB.TextBox Txt_NumeroDoc 
            Height          =   285
            Left            =   5550
            TabIndex        =   20
            Top             =   1365
            Width           =   2385
         End
         Begin VB.TextBox TxtdescTipoDoc 
            Height          =   285
            Left            =   2295
            TabIndex        =   19
            Top             =   1365
            Width           =   3255
         End
         Begin VB.TextBox txtcodtipdoc 
            Height          =   285
            Left            =   1725
            TabIndex        =   18
            Top             =   1365
            Width           =   615
         End
         Begin VB.TextBox Txt_Nombre 
            Height          =   300
            Left            =   1725
            TabIndex        =   17
            Top             =   600
            Width           =   3735
         End
         Begin VB.Frame Frame6 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   420
            Left            =   3330
            TabIndex        =   13
            Top             =   2415
            Width           =   4275
            Begin VB.OptionButton Option3 
               Caption         =   "No"
               Height          =   225
               Left            =   2670
               TabIndex        =   15
               Top             =   150
               Width           =   585
            End
            Begin VB.OptionButton Option4 
               Caption         =   "Si"
               Height          =   195
               Left            =   1890
               TabIndex        =   14
               Top             =   150
               Value           =   -1  'True
               Width           =   720
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "Vive con Trabajador"
               Height          =   195
               Left            =   60
               TabIndex        =   16
               Top             =   150
               Width           =   1440
            End
         End
         Begin NumBoxProject.NumBox inpFec_Nac 
            Height          =   285
            Left            =   1725
            TabIndex        =   30
            Top             =   1725
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   503
            TypeVal         =   3
            Mask            =   "99/99/9999"
            Formato         =   "dd/MM/yyyy"
            AllowedMask     =   -1
            MaskLen         =   10
            Aling           =   2
            Text            =   ""
            CanEmpty        =   -1
            ShowError       =   0
            Locked          =   0   'False
            Enabled         =   -1  'True
            BackColor       =   -2147483633
            ForeColor       =   -2147483630
            DecimalNumber   =   0
         End
         Begin NumBoxProject.NumBox inpFec_Ing 
            Height          =   285
            Left            =   1725
            TabIndex        =   31
            Top             =   2070
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   503
            TypeVal         =   3
            Mask            =   "99/99/9999"
            Formato         =   "dd/MM/yyyy"
            AllowedMask     =   -1
            MaskLen         =   10
            Aling           =   2
            Text            =   ""
            CanEmpty        =   -1
            ShowError       =   0
            Locked          =   0   'False
            Enabled         =   -1  'True
            BackColor       =   -2147483633
            ForeColor       =   -2147483630
            DecimalNumber   =   0
         End
         Begin NumBoxProject.NumBox inpFec_Baja 
            Height          =   315
            Left            =   4260
            TabIndex        =   32
            Top             =   2160
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            TypeVal         =   3
            Mask            =   "99/99/9999"
            Formato         =   "dd/MM/yyyy"
            AllowedMask     =   -1
            MaskLen         =   10
            Aling           =   2
            Text            =   ""
            CanEmpty        =   -1
            ShowError       =   0
            Locked          =   0   'False
            Enabled         =   -1  'True
            BackColor       =   -2147483633
            ForeColor       =   -2147483630
            DecimalNumber   =   0
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            Caption         =   "Num.Doc.Vinc.Fam"
            Height          =   195
            Left            =   5700
            TabIndex        =   100
            Top             =   240
            Width           =   1380
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            Caption         =   "Doc.Vinc.Familiar"
            Height          =   195
            Left            =   60
            TabIndex        =   96
            Top             =   240
            Width           =   1230
         End
         Begin VB.Label lbPartidaMatri 
            AutoSize        =   -1  'True
            Caption         =   "Partida Matrimonio"
            Height          =   195
            Left            =   5700
            TabIndex        =   95
            Top             =   600
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Baja"
            Height          =   195
            Left            =   3375
            TabIndex        =   39
            Top             =   2190
            Width           =   810
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Nacimiento"
            Height          =   195
            Left            =   45
            TabIndex        =   38
            Top             =   1800
            Width           =   1290
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Apelldo Materno"
            Height          =   195
            Left            =   4275
            TabIndex        =   37
            Top             =   975
            Width           =   1155
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Apelldo Paterno"
            Height          =   195
            Left            =   45
            TabIndex        =   36
            Top             =   960
            Width           =   1125
         End
         Begin VB.Label Label6 
            Caption         =   "Tipo Documento"
            Height          =   255
            Left            =   45
            TabIndex        =   35
            Top             =   1380
            Width           =   1335
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Ingreso "
            Height          =   195
            Left            =   45
            TabIndex        =   34
            Top             =   2145
            Width           =   1065
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Nombres"
            Height          =   195
            Left            =   45
            TabIndex        =   33
            Top             =   600
            Width           =   630
         End
      End
      Begin VB.Frame Frame9 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   1365
         Left            =   120
         TabIndex        =   4
         Top             =   5310
         Width           =   9705
         Begin VB.TextBox Txt_Grado 
            Height          =   300
            Left            =   1800
            TabIndex        =   91
            Top             =   990
            Width           =   4890
         End
         Begin VB.TextBox txtnac2 
            Height          =   285
            Left            =   4560
            TabIndex        =   9
            Top             =   600
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox txtdesubimuni 
            Height          =   300
            Left            =   4560
            TabIndex        =   8
            Top             =   270
            Width           =   3840
         End
         Begin VB.TextBox txtcodnacionalidad 
            Height          =   300
            Left            =   1815
            TabIndex        =   7
            Top             =   600
            Width           =   615
         End
         Begin VB.TextBox txtDescNacionalidad 
            Height          =   300
            Left            =   2415
            TabIndex        =   6
            Top             =   600
            Width           =   2115
         End
         Begin VB.TextBox txtCodubiMunicipalidad 
            Height          =   300
            Left            =   3450
            TabIndex        =   5
            Top             =   270
            Width           =   1080
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Grado De Instruccion"
            Height          =   195
            Left            =   90
            TabIndex        =   92
            Top             =   1020
            Width           =   1515
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Nacionalidad "
            Height          =   195
            Left            =   90
            TabIndex        =   11
            Top             =   630
            Width           =   975
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Ubigeo de Distrito de la Partida de Nacimiento "
            Height          =   195
            Left            =   90
            TabIndex        =   10
            Top             =   300
            Width           =   3300
         End
      End
   End
   Begin VB.TextBox txtresolucionElectoral 
      Enabled         =   0   'False
      Height          =   300
      Left            =   5430
      TabIndex        =   0
      Top             =   6150
      Width           =   1590
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3570
      TabIndex        =   1
      Top             =   9690
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_MantenimientoFamiliar.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label30 
      AutoSize        =   -1  'True
      Caption         =   "Apelldo Materno"
      Height          =   195
      Left            =   0
      TabIndex        =   93
      Top             =   0
      Width           =   1155
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      Caption         =   "Núm. de Interior"
      Height          =   195
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   1125
   End
End
Attribute VB_Name = "Frm_MantenimientoFamiliar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Saccion As String
Public scod_fabrica As String
Public stip_trabajador As String
Public scod_trabajador As String
Public sautoriza As String
Public cod_rtps As String
Public Codigo As String
Public Descripcion As String
Dim Strabaja As String
Dim SDepende As String
Dim spdt As String
Public Sec As Integer
Dim strSQL As String
Public scodubigeo  As String
Public sdesubigeo  As String
Public scoddomi  As String
Public sdesdomi  As String
Public ssexo1 As String
Public scartaatension As String
Public sBAJA As String
Public sDOMICILIO As String
Public sapellidos As String
Public stipoDocPater As String
Public codTipVia As String
Public nombreVia As String
Public numeroVia As String
Public numeroInterior  As String
Public tipoZona  As String
Public nombreZona  As String
Public referencia  As String
Public codUbigeoDomicilio  As String



Dim sVive As String



Private Sub Check1_Click()
If Check1.Value = Checked Then
    Strabaja = "SI"
Else
    Strabaja = "NO"
End If

End Sub

Private Sub Check2_Click()
If Check2.Value = Checked Then
    SDepende = "SI"
Else
    SDepende = "NO"
End If
End Sub

Private Sub Check3_Click()
If Check3.Value = Checked Then
    sautoriza = "S"
Else
    sautoriza = "N"
End If

End Sub

Private Sub Check4_Click()
Dim sedad As Integer
txtresolucionElectoral.Enabled = False
If Check4.Value = 1 Then
    If inpFec_Nac.Text = "" Or Txt_Tipo.Text = "" Then
         MsgBox "Debe ingresar la fecha de Nacimiento y el Tipo de Familiar"
         Check4.Value = 0
    Else
            sedad = DateDiff("YYYY", inpFec_Nac.Text, Now())
        
            If Txt_Tipo.Text = "03" And sedad >= 18 Then
             txtresolucionElectoral.Enabled = True
        
            Else
             MsgBox "Esta opción es solo para los hijos mayores de 18"
             Check4.Value = 0
             txtresolucionElectoral.Text = ""
            End If
         
      End If
     
  End If
End Sub

Private Sub Chk_Pdt_Click()
If Chk_Pdt.Value = Checked Then
    spdt = "S"
Else
    spdt = "N"
End If

End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
   DTPicker2.SetFocus
End If


End Sub

Public Sub BUSCA_PARENTESCO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción',cod_rtps as 'cod_rtps' FROM  Rh_Tipo_Parentesco WHERE flg_seleccionable='s' and Cod_Tipo = '" & Trim(Me.Txt_Tipo.Text) & "'"
                    Me.Txt_Destipo = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Me.txttipo2 = Trim(DevuelveCampo1(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneralRTPS
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Tipo as 'Código', Descripción as 'Descripción',cod_rtps as 'cod_rtps' FROM Rh_Tipo_Parentesco WHERE flg_seleccionable='s' and Descripción LIKE '%" & Trim(Me.Txt_Destipo.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Cod_Tipo as 'Código', Descripción AS 'Descripción' ,cod_rtps as 'cod_rtps'FROM Rh_Tipo_Parentesco where flg_seleccionable='s' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos1
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Destipo = Trim(Descripcion)
                        Me.txttipo2 = Trim(cod_rtps)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    cod_rtps = ""
    If Txt_Tipo = "04" Then
        lbPartidaMatri.Visible = True
        txtPartidaMatri.Visible = True
    Else
        lbPartidaMatri.Visible = True
        txtPartidaMatri.Visible = True
    End If
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_BAJA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT des_motivo_baja as 'Descripción' FROM  RH_Motivo_Baja_Derechohabiente WHERE flg_seleccionable='s' and cod_motivo_baja = '" & Trim(Me.txtcodbaja.Text) & "'"
                    Me.txtdescbaja = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_motivo_baja as 'Código', des_motivo_baja as 'Descripción' FROM RH_Motivo_Baja_Derechohabiente WHERE des_motivo_baja LIKE '%" & Trim(Me.txtdescbaja.Text) & "%'  and flg_seleccionable='s' ORDER BY des_motivo_baja"
                    Else
                        oTipo.sQuery = "SELECT cod_motivo_baja as 'Código', des_motivo_baja AS 'Descripción' FROM RH_Motivo_Baja_Derechohabiente where flg_seleccionable='s'  ORDER BY des_motivo_baja"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcodbaja = Trim(Codigo)
                        Me.txtdescbaja = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub LIMPIAR_DATA()

End Sub

Public Sub BUSCA_DOCUMENTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT descripcion as 'Descripción',cod_tipdocide_rtps as 'cod_rtps' FROM  Rh_Tipo_Documentos_Identificacion WHERE flg_seleccionable='s' and cod_tipodocide = '" & Trim(Me.txtcodtipdoc.Text) & "'"
                    Me.TxtdescTipoDoc = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Me.txtdoc2 = Trim(DevuelveCampo1(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneralRTPS
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_tipodocide as 'Código', descripcion as 'Descripción',cod_tipdocide_rtps as 'cod_rtps'  FROM Rh_Tipo_Documentos_Identificacion WHERE descripcion LIKE '%" & Trim(Me.TxtdescTipoDoc.Text) & "%'  and flg_seleccionable='s' ORDER BY cod_tipodocide"
                    Else
                        oTipo.sQuery = "SELECT cod_tipodocide as 'Código', descripcion AS 'Descripción',cod_tipdocide_rtps as 'cod_rtps'  FROM Rh_Tipo_Documentos_Identificacion where flg_seleccionable='s'  ORDER BY cod_tipodocide"
                    End If
                    
                    oTipo.Cargar_Datos1
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcodtipdoc = Trim(Codigo)
                        Me.TxtdescTipoDoc = Trim(Descripcion)
                        Me.txtdoc2 = Trim(cod_rtps)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    cod_rtps = ""
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_NACIONALIDAD(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT descripcion as 'Descripción',cod_rtps as 'cod_rtps' FROM  CN_PAISES WHERE cod_pais = '" & Trim(Me.txtCodNacionalidad.Text) & "'"
                    Me.txtDescNacionalidad = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Me.txtnac2 = Trim(DevuelveCampo1(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneralRTPS
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_pais as 'Código', descripcion as 'Descripción',cod_rtps as 'cod_rtps'  FROM CN_PAISES WHERE descripcion LIKE '%" & Trim(Me.txtDescNacionalidad.Text) & "%' ORDER BY cod_pais"
                    Else
                        oTipo.sQuery = "SELECT cod_pais as 'Código', descripcion AS 'Descripción',cod_rtps as 'cod_rtps'  FROM CN_PAISES ORDER BY cod_pais"
                    End If
                    
                    oTipo.Cargar_Datos1
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCodNacionalidad = Trim(Codigo)
                        Me.txtDescNacionalidad = Trim(Descripcion)
                        Me.txtnac2 = Trim(cod_rtps)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    cod_rtps = ""
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_ZONA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT des_zona as 'Descripción' FROM  TG_Zona WHERE cod_zona = '" & Trim(Me.txtCodZona.Text) & "'"
                    Me.txtDescZona = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_zona as 'Código', des_zona as 'Descripción' FROM TG_Zona WHERE des_zona LIKE '%" & Trim(Me.txtDescZona.Text) & "%' ORDER BY cod_zona"
                    Else
                        oTipo.sQuery = "SELECT cod_zona as 'Código', des_zona AS 'Descripción' FROM TG_Zona ORDER BY cod_zona"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCodZona = Trim(Codigo)
                        Me.txtDescZona = Trim(Descripcion)
                       
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_TIPOVIA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT des_via as 'Descripción' FROM  TG_Via WHERE cod_via = '" & Trim(Me.TxtCodTipVia.Text) & "'"
                    Me.TxtDescTipVia = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_via as 'Código', des_via as 'Descripción' FROM TG_Via WHERE des_via LIKE '%" & Trim(Me.TxtDescTipVia.Text) & "%' ORDER BY cod_via"
                    Else
                        oTipo.sQuery = "SELECT cod_via as 'Código', des_vi AS 'Descripción' FROM TG_Via ORDER BY cod_via"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.TxtCodTipVia = Trim(Codigo)
                        Me.TxtDescTipVia = Trim(Descripcion)
                       
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Private Sub DTPicker2_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    Check1.SetFocus
End If
End Sub

Private Sub chkVive_Click()
 If Me.chkVive.Value = 1 Then
    sVive = "S"
 Else
    sVive = "N"
 End If
End Sub

Private Sub Form_Load()
sautoriza = "N"
'DTPicker2.Value = Date
'DTPicker1.Value = Date
'sVive = "N"
Me.frDomicilio.Visible = False
chkVive.Value = 1
Strabaja = "NO"
sautoriza = "N"
spdt = "N"
SDepende = "NO"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    If inpFec_Nac.Text = "" Then
        MsgBox "Debe ingresar la Fecha de Nacimiento"
        Exit Sub
     End If
     
    Grabar
    
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub Txt_Apellidos_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Txt_Apellidos = UCase(Txt_Apellidos)
    Txt_Grado.SetFocus
End If

End Sub

Private Sub inpFec_Baja_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtCodubiMunicipalidad.SetFocus
End If
End Sub

Private Sub inpFec_Ing_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    inpFec_Baja.SetFocus

End If
End Sub
Private Sub inpFec_Nac_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    
        inpFec_Ing.SetFocus
End If
End Sub

Private Sub optestado_Click(Index As Integer)
If optestado(1).Value = True Then
    Label13.Visible = True
    txtcodbaja.Visible = True
    txtdescbaja.Visible = True
    Label5.Visible = True
    Me.inpFec_Ing.Visible = True
    Label5.Visible = False
    Me.inpFec_Ing.Visible = False
    
 Else
    txtcodbaja.Text = ""
    txtdescbaja.Text = ""
    Label13.Visible = False
    txtcodbaja.Visible = False
    txtdescbaja.Visible = False
    Label5.Visible = True
    Me.inpFec_Ing.Visible = True
 End If
End Sub

Private Sub Option3_Click()
    Me.frDomicilio.Visible = True
    TxtCodTipVia = ""
    TxtDescTipVia = ""
    txtVia = ""
    txtNumVia = ""
    TxtInt = ""
    txtCodZona = ""
    txtDescZona = ""
    txtnomzona = ""
    txtrefe = ""
    txtubiDomicilio = ""
    txtdesubidomicilio = ""
End Sub

Private Sub Option4_Click()
    Me.frDomicilio.Visible = False
    TxtCodTipVia = codTipVia
    'TxtDescTipVia = ""
    txtVia = nombreVia
    txtNumVia = numeroVia
    TxtInt = numeroInterior
    txtCodZona = tipoZona
    'txtDescZona = ""
    txtnomzona = nombreZona
    txtrefe = referencia
    txtubiDomicilio = codUbigeoDomicilio
    'txtdesubidomicilio = ""
        
End Sub

Private Sub Txt_Destipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BUSCA_PARENTESCO (2)
    If Txt_Tipo.Text = "06" Then
        txtcartamedica.Visible = True
        Label11.Visible = True
        frmtipoPaternidad.Visible = True
        txtcartamedica.SetFocus
    Else
        Txt_Nombre.SetFocus
    End If
    
End If

End Sub

Private Sub Txt_Grado_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Txt_Grado = UCase(Txt_Grado)
   ' DTPicker1.SetFocus
End If

End Sub

Private Sub Txt_Nombre_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtapell_pat.SetFocus
End If
End Sub

Private Sub Txt_NumeroDoc_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    inpFec_Nac.SetFocus
End If
End Sub


Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
        txtcartamedica.Visible = False
        Label11.Visible = False
If KeyAscii = 13 Then
    If Txt_Tipo <> "" Then
        BUSCA_PARENTESCO (1)
         Txt_Nombre.SetFocus
    Else
        BUSCA_PARENTESCO (2)
         Txt_Nombre.SetFocus
    End If
    If Txt_Tipo.Text = "06" Then
        txtcartamedica.Visible = True
        Label11.Visible = True
        frmtipoPaternidad.Visible = True
        txtcartamedica.SetFocus
    Else
        frmtipoPaternidad.Visible = False
        txtcartamedica = ""
        Me.opt1 = False: Me.opt2 = False: Me.opt5 = False
        
    End If
    
    
    
End If

End Sub

Sub Grabar()
Dim SQL As String
On Error GoTo hand
 
  If optsexo(0).Value = True Then
    ssexo1 = "M"
  Else
    ssexo1 = "F"
  End If
  
If txttipo2.Text <> "" Then
  If txttipo2.Text = "4" Then
    scartaatension = "1"
  Else
    scartaatension = "0"
  End If
End If
    
If optestado(0).Value = True Then
     sBAJA = "A"
Else
    sBAJA = "I"
  End If
    
If Option4.Value = True Then
     sDOMICILIO = "S"
Else
    sDOMICILIO = "N"
  End If
If Txt_Tipo.Text = "06" Then
  If opt1.Value = True Then
     stipoDocPater = "1"
  ElseIf opt2.Value = True Then
    stipoDocPater = "2"
  Else
    stipoDocPater = "3"
  End If
Else
    stipoDocPater = ""
End If
sapellidos = txtapell_pat.Text & " " & txtapell_mat.Text

    
    SQL = "Rh_Actualiza_Datos_Familiares1 '" & Saccion & "','" & Trim(scod_fabrica) & "','" & Trim(stip_trabajador) & "','" & Trim(scod_trabajador) & _
    "','" & Trim(Txt_Tipo) & "','" & Trim(Sec) & "','" & Trim(sapellidos) & _
    "','" & Trim(Strabaja) & "','" & Trim(SDepende) & "','" & Trim(inpFec_Nac.Text) & "','" & Trim(Txt_Grado) & "','" & Trim(vusu) & "','" & Trim(ComputerName) & "','" & Trim(sautoriza) & "','" & Trim(spdt) & "','" & Trim(inpFec_Ing.Text) & _
    "','" & Trim(txtcodtipdoc) & "','" & Trim(Txt_NumeroDoc) & "','" & Trim(txtapell_pat) & "','" & Trim(txtapell_mat) & "','" & Trim(Txt_Nombre) & "','" & Trim(ssexo1) & "','" & Trim(scartaatension) & "','" & Trim(txtcartamedica) & "','" & Trim(sBAJA) & "','" & Trim(txtcodbaja) & "','" & Trim(inpFec_Baja.Text) & _
    "','" & Trim(txtresolucionElectoral) & "','" & Trim(sDOMICILIO) & "','" & Trim(txtCodubiMunicipalidad) & "','" & Trim(txtCodNacionalidad) & "','" & Trim(TxtCodTipVia) & "','" & Trim(txtVia) & "','" & Trim(txtNumVia) & "','" & Trim(TxtInt) & "','" & Trim(txtCodZona) & _
    "','" & Trim(txtnomzona) & "','" & Trim(txtrefe) & "','" & Trim(txtubiDomicilio) & "','" & IIf(Me.chkVive.Value, "S", "N") & "','" & Trim(stipoDocPater) & "','" & Trim(txttipDicPat) & "','" & Trim(txtPartidaMatri) & "" & _
    "','" & Trim(txtCodTipDocVinFam) & "','" & Trim(txtNumDocVincFam) & "'"
         
    Call ExecuteSQL(cCONNECT, SQL)
    Unload Me
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "DATOS FAMILIARES"
End Sub


Private Sub txtapell_pat_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtapell_mat.SetFocus
End If
End Sub
Private Sub txtapell_mat_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtcodtipdoc.SetFocus
End If
End Sub
Private Sub txtcartamedica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txttipDicPat.SetFocus
End If
End Sub

Private Sub txtcodbaja_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtcodbaja.Text <> "" Then
        BUSCA_BAJA (1)
        
    Else
        BUSCA_BAJA (2)
    End If
    Txt_Tipo.SetFocus
End If
 
End Sub

Private Sub txtcodnacionalidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtCodNacionalidad.Text <> "" Then
        BUSCA_NACIONALIDAD (1)
        
    Else
        BUSCA_NACIONALIDAD (2)
    End If
    If frDomicilio.Visible = True Then
        TxtCodTipVia.SetFocus
    Else
        Txt_Grado.SetFocus
    End If
End If
End Sub

Private Sub txtcodtipdoc_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtcodtipdoc.Text <> "" Then
        BUSCA_DOCUMENTO (1)
        
    Else
        BUSCA_DOCUMENTO (2)
    End If
   Txt_NumeroDoc.SetFocus
End If
 
End Sub

Private Sub txtCodTipDocVinFam_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BUSCA_TIPDOCVINFAM (1)
End Sub

Private Sub TxtCodTipVia_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If TxtCodTipVia.Text <> "" Then
        BUSCA_TIPOVIA (1)
        
    Else
        BUSCA_TIPOVIA (2)
    End If
    txtVia.SetFocus
End If
End Sub

Private Sub BUSCA_TIPDOCVINFAM(Opcion As Integer)
    On Error GoTo SALTO_ERROR
    
    Dim oRs As Recordset
    Dim sTitulo As String
    Dim iRegistros As Long
        
    sTitulo = "BUSQUEDA DE TIPO DOCUMENTO DE VINCULO FAMILIAR "
    
    txtCodTipDocVinFam = UCase(Trim(txtCodTipDocVinFam.Text))
    txtDesTipDocVinFam = UCase(Trim(txtDesTipDocVinFam.Text))
    
    strSQL = "SELECT CodDocVinculoFamiliar AS [CODIGO],DocVinculoFamiliar AS [TIPO DOCUMENTO] FROM TR_DOCUMENTOVINCULOFAMILIAR "
    
    Select Case Opcion
        'BUSCA POR CODIGO
        Case 1: strSQL = strSQL & "WHERE CodDocVinculoFamiliar LIKE '%" & txtCodTipDocVinFam.Text & "%' ORDER BY CodDocVinculoFamiliar"
        'BUSCA POR EMPRESA
        Case 2: strSQL = strSQL & "WHERE DocVinculoFamiliar LIKE '%" & txtDesTipDocVinFam.Text & "%' ORDER BY DocVinculoFamiliar"
    End Select
    
    
    
    With frmBusqGeneral3
        .Caption = sTitulo
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        With .gexLista
            .Columns(1).Width = 800
            .Columns(1).TextAlignment = jgexAlignCenter
            .Columns(2).Width = 4000
        End With
        
        Set oRs = .gexLista.ADORecordset
        iRegistros = oRs.RecordCount
        If iRegistros > 1 Then .Show vbModal
        If iRegistros = 1 Then .cmdAceptar_Click
        
        If Codigo <> "" Then
            txtCodTipDocVinFam = Codigo
            txtDesTipDocVinFam = Descripcion
            txtNumDocVincFam.SetFocus
        Else
            txtCodTipDocVinFam = Empty
            txtDesTipDocVinFam = Empty
        End If
    End With
    Unload frmBusqGeneral3
    Codigo = Empty
    Descripcion = Empty
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTitulo
End Sub
Private Sub txtCodubiMunicipalidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    frm_Mantenimiento_Ubigeo.Saccion = "M"
    frm_Mantenimiento_Ubigeo.Show 1
    txtCodubiMunicipalidad.Text = scodubigeo
    txtdesubimuni.Text = sdesubigeo
    Set frm_Mantenimiento_Ubigeo = Nothing
    txtCodNacionalidad.SetFocus
End If
End Sub

Private Sub txtCodZona_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtCodZona.Text <> "" Then
        BUSCA_ZONA (1)
        
    Else
        BUSCA_ZONA (2)
    End If
   txtnomzona.SetFocus
End If
End Sub

Private Sub txtDesTipDocVinFam_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BUSCA_TIPDOCVINFAM (2)
End Sub

Private Sub TxtInt_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtCodZona.SetFocus
End If
End Sub
Private Sub txtnomzona_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtrefe.SetFocus
End If
End Sub

Private Sub txtNumDocVincFam_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Txt_Nombre.SetFocus
End Sub

Private Sub txtNumVia_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
TxtInt.SetFocus
End If
End Sub

Private Sub txtrefe_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtubiDomicilio.SetFocus
End If
End Sub

Private Sub txttipDicPat_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Txt_Nombre.SetFocus
End If
End Sub

Private Sub txtubiDomicilio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    frm_Mantenimiento_Ubigeo.Saccion = "D"
    frm_Mantenimiento_Ubigeo.Show 1
    txtubiDomicilio.Text = scoddomi
    txtdesubidomicilio.Text = sdesdomi
    Set frm_Mantenimiento_Ubigeo = Nothing
    Txt_Grado.SetFocus
End If
End Sub

Private Sub txtVia_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtNumVia.SetFocus
End If
End Sub


