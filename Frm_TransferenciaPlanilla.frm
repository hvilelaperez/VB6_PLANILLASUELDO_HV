VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_TransferenciaPlanilla 
   Caption         =   "Pase A Planilla"
   ClientHeight    =   4965
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8685
   LinkTopic       =   "Form1"
   ScaleHeight     =   4965
   ScaleWidth      =   8685
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2880
      TabIndex        =   2
      Top             =   4440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~PASE~Verdadero~Verdadero~&Pase~0~0~1~~0~Falso~Falso~&Pase~~1~0~SALIR~Verdadero~Verdadero~&Salir~1~0~3~~0~Falso~Falso~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8535
      Begin GridEX20.GridEX GridEX1 
         Height          =   4215
         Left            =   75
         TabIndex        =   1
         Top             =   120
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   7435
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_TransferenciaPlanilla.frx":0000
         Column(2)       =   "Frm_TransferenciaPlanilla.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_TransferenciaPlanilla.frx":016C
         FormatStyle(2)  =   "Frm_TransferenciaPlanilla.frx":02A4
         FormatStyle(3)  =   "Frm_TransferenciaPlanilla.frx":0354
         FormatStyle(4)  =   "Frm_TransferenciaPlanilla.frx":0408
         FormatStyle(5)  =   "Frm_TransferenciaPlanilla.frx":04E0
         FormatStyle(6)  =   "Frm_TransferenciaPlanilla.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_TransferenciaPlanilla.frx":0678
      End
   End
End
Attribute VB_Name = "Frm_TransferenciaPlanilla"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ano As String
Public Mes As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "PASE"

Case "SALIR"
    Unload Me

End Select
End Sub
Sub mostrar()
Dim strSQL As String
On Error GoTo Fin



strSQL = "Rh_Sm_Muestra_Pase_Planilla '" & ano & "','" & Mes & "'"
   
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

      
    GridEX1.Columns("Cod_Fabrica").Width = 0
    'GridEX1.Columns("Cod_Tipo_Pago").Width = 0
    GridEX1.Columns("Num_Corre_Planilla_Pago").Width = 0


    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    
    
    
    GridEX1.Columns("Trabajador").Width = 2000
    GridEX1.Columns("Trabajador").Caption = "Trabajador"
    GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter
    
    
    
    GridEX1.Columns("sec").Width = 500
    GridEX1.Columns("sec").Caption = "Sec"
    GridEX1.Columns("sec").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cuota").Width = 800
    GridEX1.Columns("Cuota").Caption = "Cuota"
    GridEX1.Columns("Cuota").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Monto").Width = 1000
    GridEX1.Columns("Monto").Caption = "Monto"
    GridEX1.Columns("Monto").HeaderAlignment = jgexAlignCenter
    
    
    
    GridEX1.Columns("Ano").Width = 600
    GridEX1.Columns("Ano").Caption = "Año"
    GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter



    GridEX1.Columns("Mes").Width = 500
    GridEX1.Columns("Mes").Caption = "Mes"
    GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter

    
    GridEX1.Columns("SEL").ColumnType = jgexCheckBox
    GridEX1.Columns("SEL").Visible = True
    GridEX1.Columns("SEL").EditType = jgexEditCheckBox
    GridEX1.Columns("SEL").Width = 500
    

    
    
 
    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


