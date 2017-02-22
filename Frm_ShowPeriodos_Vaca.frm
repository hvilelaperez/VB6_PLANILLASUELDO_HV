VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm_ShowPeriodos_Vaca 
   Caption         =   "Periodo De Vacaciones"
   ClientHeight    =   3540
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8415
   LinkTopic       =   "Form1"
   ScaleHeight     =   3540
   ScaleWidth      =   8415
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   3600
      TabIndex        =   1
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   3015
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8415
      Begin GridEX20.GridEX GridEX1 
         Height          =   2775
         Left            =   45
         TabIndex        =   2
         Top             =   120
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   4895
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
         Column(1)       =   "Frm_ShowPeriodos_Vaca.frx":0000
         Column(2)       =   "Frm_ShowPeriodos_Vaca.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowPeriodos_Vaca.frx":016C
         FormatStyle(2)  =   "Frm_ShowPeriodos_Vaca.frx":02A4
         FormatStyle(3)  =   "Frm_ShowPeriodos_Vaca.frx":0354
         FormatStyle(4)  =   "Frm_ShowPeriodos_Vaca.frx":0408
         FormatStyle(5)  =   "Frm_ShowPeriodos_Vaca.frx":04E0
         FormatStyle(6)  =   "Frm_ShowPeriodos_Vaca.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowPeriodos_Vaca.frx":0678
      End
   End
End
Attribute VB_Name = "Frm_ShowPeriodos_Vaca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Stip_trabajador As String
Public scod_trabajador As String

Private Sub Command1_Click()
Unload Me
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

    strSQL = "Rh_Sm_Muestra_Periodos_Vacaciones  '002','" & Stip_trabajador & "','" & scod_trabajador & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.FrozenColumns = 5
    
    GridEX1.Columns("Ano").Width = 800
    GridEX1.Columns("Ano").Caption = "Periodo"
    GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Status").Width = 1000
    GridEX1.Columns("Status").Caption = "Status"
    GridEX1.Columns("Status").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Fec_Minima").Width = 1000
    GridEX1.Columns("Fec_Minima").Caption = "FecMinima"
    GridEX1.Columns("Fec_Minima").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Fec_programada").Width = 1000
    GridEX1.Columns("Fec_programada").Caption = "FecProgra"
    GridEX1.Columns("Fec_programada").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Dias_Efectivos_Trabajados").Width = 1000
    GridEX1.Columns("Dias_Efectivos_Trabajados").Caption = "Dias Trabajados"
    GridEX1.Columns("Dias_Efectivos_Trabajados").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Dias_Compensados").Width = 1000
    GridEX1.Columns("Dias_Compensados").Caption = "Dias Compe"
    GridEX1.Columns("Dias_Compensados").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Dias_Compensados").Width = 1000
    GridEX1.Columns("Dias_Compensados").Caption = "Dias Compe"
    GridEX1.Columns("Dias_Compensados").HeaderAlignment = jgexAlignCenter

       
    
    

    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

