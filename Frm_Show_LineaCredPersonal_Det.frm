VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm_Show_LineaCredPersonal_Det 
   Caption         =   "Detalle Consumo - Linea de Credito de Venta"
   ClientHeight    =   5055
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5055
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Txt_Otros 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004000&
      Height          =   300
      Left            =   1505
      TabIndex        =   6
      Text            =   "0"
      Top             =   4690
      Width           =   1000
   End
   Begin VB.TextBox Txt_Monto1 
      Alignment       =   1  'Right Justify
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
      Height          =   300
      Left            =   8040
      TabIndex        =   5
      Text            =   "0"
      Top             =   4690
      Width           =   1000
   End
   Begin VB.TextBox Txt_Monto 
      Alignment       =   1  'Right Justify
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
      Height          =   300
      Left            =   4695
      TabIndex        =   3
      Text            =   "0"
      Top             =   4690
      Width           =   1000
   End
   Begin VB.Frame Frame1 
      Height          =   4575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9135
      Begin GridEX20.GridEX GridEX1 
         Height          =   4335
         Left            =   75
         TabIndex        =   1
         Top             =   120
         Width           =   9015
         _ExtentX        =   15901
         _ExtentY        =   7646
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Show_LineaCredPersonal_Det.frx":0000
         Column(2)       =   "Frm_Show_LineaCredPersonal_Det.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Show_LineaCredPersonal_Det.frx":016C
         FormatStyle(2)  =   "Frm_Show_LineaCredPersonal_Det.frx":02A4
         FormatStyle(3)  =   "Frm_Show_LineaCredPersonal_Det.frx":0354
         FormatStyle(4)  =   "Frm_Show_LineaCredPersonal_Det.frx":0408
         FormatStyle(5)  =   "Frm_Show_LineaCredPersonal_Det.frx":04E0
         FormatStyle(6)  =   "Frm_Show_LineaCredPersonal_Det.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Show_LineaCredPersonal_Det.frx":0678
      End
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Cta.Cte. Otros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004000&
      Height          =   195
      Left            =   90
      TabIndex        =   7
      Top             =   4720
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Monto Cancelado"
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
      Left            =   6240
      TabIndex        =   4
      Top             =   4720
      Width           =   1500
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Monto Consumo"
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
      Height          =   195
      Left            =   3120
      TabIndex        =   2
      Top             =   4720
      Width           =   1365
   End
End
Attribute VB_Name = "Frm_Show_LineaCredPersonal_Det"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sCod_PerLinCre As Integer
Public sConsumido_Otros As Double

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
 
strSQL = "Rh_Sm_Muestra_Detalle_Consumo_Linea_Credito_Personal " & sCod_PerLinCre & ""

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
Txt_Monto.Text = Format(GridEX1.Value(GridEX1.Columns("Tot_Consumido").Index), "#,##0.00")
Txt_Monto1.Text = Format(GridEX1.Value(GridEX1.Columns("Tot_Cancelado").Index), "#,##0.00")
Txt_Otros.Text = Format(sConsumido_Otros, "#,##0.00")

GridEX1.Columns("Clp_Codigo").Width = 0
GridEX1.Columns("Cod_PerLinCre").Width = 0
GridEX1.Columns("Tot_Consumido").Width = 0
GridEX1.Columns("Tot_Cancelado").Width = 0
' Status  Origen  Clp_Codigo  Cod_PerLinCre

GridEX1.Columns("Cod_TipDoc").Width = 800
GridEX1.Columns("Cod_TipDoc").Caption = "Tipo Doc"
GridEX1.Columns("Cod_TipDoc").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Cod_TipDoc").TextAlignment = jgexAlignCenter

GridEX1.Columns("Ser_Docum").Width = 600
GridEX1.Columns("Ser_Docum").Caption = "Serie"
GridEX1.Columns("Ser_Docum").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Ser_Docum").TextAlignment = jgexAlignCenter

GridEX1.Columns("Num_Docum").Width = 1100
GridEX1.Columns("Num_Docum").Caption = "Numero"
GridEX1.Columns("Num_Docum").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Num_Docum").TextAlignment = jgexAlignCenter

GridEX1.Columns("Imp_Facturado").Width = 1300
GridEX1.Columns("Imp_Facturado").Caption = "Imp.Consumido"
GridEX1.Columns("Imp_Facturado").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Imp_Facturado").TextAlignment = jgexAlignRight

GridEX1.Columns("Imp_Cancelado").Width = 1300
GridEX1.Columns("Imp_Cancelado").Caption = "Imp.Cancelado"
GridEX1.Columns("Imp_Cancelado").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Imp_Cancelado").TextAlignment = jgexAlignRight

GridEX1.Columns("Imp_Saldo").Width = 1250
GridEX1.Columns("Imp_Saldo").Caption = "Imp.Pendiente"
GridEX1.Columns("Imp_Saldo").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Imp_Saldo").TextAlignment = jgexAlignRight

GridEX1.Columns("Status").Width = 1500
GridEX1.Columns("Status").Caption = "Status"
GridEX1.Columns("Status").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Status").TextAlignment = jgexAlignLeft

GridEX1.Columns("Origen").Width = 1150
GridEX1.Columns("Origen").Caption = "Origen"
GridEX1.Columns("Origen").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Origen").TextAlignment = jgexAlignLeft

GridEX1.Columns("Imp_Facturado").Format = "#,##0.00"
GridEX1.Columns("Imp_Cancelado").Format = "#,##0.00"
GridEX1.Columns("Imp_Saldo").Format = "#,##0.00"

Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


