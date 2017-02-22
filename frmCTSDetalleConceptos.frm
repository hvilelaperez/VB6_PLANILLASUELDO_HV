VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmCTSDetalleConceptos 
   Caption         =   "Base Computable- Cálculo CTS"
   ClientHeight    =   5205
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9615
   LinkTopic       =   "Form1"
   ScaleHeight     =   5205
   ScaleWidth      =   9615
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir"
      Height          =   555
      Left            =   8025
      TabIndex        =   1
      Top             =   4410
      Width           =   1395
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4140
      Left            =   105
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   45
      Width           =   9420
      _ExtentX        =   16616
      _ExtentY        =   7303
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
      Column(1)       =   "frmCTSDetalleConceptos.frx":0000
      Column(2)       =   "frmCTSDetalleConceptos.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCTSDetalleConceptos.frx":016C
      FormatStyle(2)  =   "frmCTSDetalleConceptos.frx":02A4
      FormatStyle(3)  =   "frmCTSDetalleConceptos.frx":0354
      FormatStyle(4)  =   "frmCTSDetalleConceptos.frx":0408
      FormatStyle(5)  =   "frmCTSDetalleConceptos.frx":04E0
      FormatStyle(6)  =   "frmCTSDetalleConceptos.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmCTSDetalleConceptos.frx":0678
   End
End
Attribute VB_Name = "frmCTSDetalleConceptos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Fabrica As String
Public sTipo_Planilla As String
Public Num_Corre_Cts As Long
Public sTip_Trabajador As String
Public sCod_Trabajador  As String

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Public Sub Buscar()

Dim strSQL As String

On Error GoTo Fin

    strSQL = "RH_CTS_MUESTRA_BASE_IMPONIBLE_CALCULO_CTS '" & sCod_Fabrica & "','" & sTipo_Planilla & "'," & Num_Corre_Cts & ",'" & sTip_Trabajador & "','" & sCod_Trabajador & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.Columns("CONCEPTO").Width = 1000
    GridEX1.Columns("DESCRIPCION").Width = 4000
    GridEX1.Columns("IMPORTE").Width = 2000
    
    GridEX1.Columns("CONCEPTO").Caption = "Concepto"
    GridEX1.Columns("DESCRIPCION").Caption = "Descripcion"
    GridEX1.Columns("IMPORTE").Caption = "Importe"
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

