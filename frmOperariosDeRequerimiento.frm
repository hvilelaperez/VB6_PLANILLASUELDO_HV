VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmOperariosDeRequerimiento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Trabajadores por Requerimiento"
   ClientHeight    =   7635
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10185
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
   ScaleHeight     =   7635
   ScaleWidth      =   10185
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8940
      TabIndex        =   0
      Top             =   7110
      Width           =   1200
   End
   Begin VB.TextBox txtNumRequerimiento 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000018&
      Enabled         =   0   'False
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
      Left            =   7230
      TabIndex        =   6
      Top             =   135
      Width           =   765
   End
   Begin VB.TextBox txtSecuencia 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000018&
      Enabled         =   0   'False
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
      Left            =   8220
      TabIndex        =   5
      Top             =   135
      Width           =   495
   End
   Begin VB.TextBox TxtNom_Fabrica 
      BackColor       =   &H80000018&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1455
      TabIndex        =   3
      Top             =   135
      Width           =   3615
   End
   Begin VB.TextBox Txtcod_Fabrica 
      BackColor       =   &H80000018&
      Enabled         =   0   'False
      Height          =   285
      Left            =   975
      MaxLength       =   3
      TabIndex        =   2
      Top             =   135
      Width           =   465
   End
   Begin GridEX20.GridEX grxTrabajadores 
      Height          =   6465
      Left            =   30
      TabIndex        =   1
      Top             =   600
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   11404
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      GridLines       =   2
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmOperariosDeRequerimiento.frx":0000
      Column(2)       =   "frmOperariosDeRequerimiento.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmOperariosDeRequerimiento.frx":016C
      FormatStyle(2)  =   "frmOperariosDeRequerimiento.frx":0298
      FormatStyle(3)  =   "frmOperariosDeRequerimiento.frx":0348
      FormatStyle(4)  =   "frmOperariosDeRequerimiento.frx":03FC
      FormatStyle(5)  =   "frmOperariosDeRequerimiento.frx":04D4
      FormatStyle(6)  =   "frmOperariosDeRequerimiento.frx":058C
      ImageCount      =   0
      PrinterProperties=   "frmOperariosDeRequerimiento.frx":066C
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "Requerimiento Nª"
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
      Left            =   5340
      TabIndex        =   8
      Top             =   180
      Width           =   1725
   End
   Begin VB.Label Label61 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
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
      Left            =   8040
      TabIndex        =   7
      Top             =   90
      Width           =   135
   End
   Begin VB.Label Label54 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "Fabrica"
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
      Left            =   165
      TabIndex        =   4
      Top             =   180
      Width           =   735
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      BorderWidth     =   2
      Height          =   555
      Left            =   30
      Top             =   30
      Width           =   10125
   End
End
Attribute VB_Name = "frmOperariosDeRequerimiento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public COD_FABRICA As String
Public REQUERIMIENTO As Integer
Public SECUENCIA As Integer

Private strSQL As String

Private Sub Form_Load()
    strSQL = "RH_REQUERIMIENTO_DETALLE_TRABAJADORES '" & COD_FABRICA & "', " & CStr(REQUERIMIENTO) & ", " & CStr(SECUENCIA)
    With grxTrabajadores
        Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
        With .Columns("TIP_TRABAJADOR")
            .Width = 500
            .Caption = "Tipo"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
        With .Columns("COD_TRABAJADOR")
            .Width = 800
            .Caption = "Código"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("APELLIDO_PATERNO")
            .Width = 1400
            .Caption = "Ape. Patterno"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("APELLIDO_MATERNO")
            .Width = 1400
            .Caption = "Ape. Materno"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("NOMBRE_TRABAJADOR")
            .Width = 3500
            .Caption = "Nombres"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("FEC_INGRESO")
            .Width = 1000
            .Caption = "Ingreso"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
        With .Columns("FEC_CESE")
            .Width = 1000
            .Caption = "Cese"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
    End With
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub
