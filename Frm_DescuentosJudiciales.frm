VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_DescuentosJudiciales 
   Caption         =   "Descuentos Juciales"
   ClientHeight    =   4680
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10230
   LinkTopic       =   "Form1"
   ScaleHeight     =   4680
   ScaleWidth      =   10230
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   4560
      TabIndex        =   2
      Top             =   4080
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10215
      Begin GridEX20.GridEX GridEX1 
         Height          =   3615
         Left            =   60
         TabIndex        =   1
         Top             =   240
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   6376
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
         Column(1)       =   "Frm_DescuentosJudiciales.frx":0000
         Column(2)       =   "Frm_DescuentosJudiciales.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_DescuentosJudiciales.frx":016C
         FormatStyle(2)  =   "Frm_DescuentosJudiciales.frx":02A4
         FormatStyle(3)  =   "Frm_DescuentosJudiciales.frx":0354
         FormatStyle(4)  =   "Frm_DescuentosJudiciales.frx":0408
         FormatStyle(5)  =   "Frm_DescuentosJudiciales.frx":04E0
         FormatStyle(6)  =   "Frm_DescuentosJudiciales.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_DescuentosJudiciales.frx":0678
      End
   End
End
Attribute VB_Name = "Frm_DescuentosJudiciales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_fabrica  As String
Public Stip_planilla As String
Public snum_corre_planilla As String
Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "RH_sm_muestra_retenciones_judiciales  '" & scod_fabrica & "','" & Stip_planilla & "','" & snum_corre_planilla & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.FrozenColumns = 5
    
    GridEX1.Columns("COD_FABRICA").Width = 0
    
    GridEX1.Columns("CODIGO").Width = 1000
    GridEX1.Columns("CODIGO").Caption = "Codigo"
    GridEX1.Columns("CODIGO").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Trabajador").Width = 2000
    GridEX1.Columns("Trabajador").Caption = "Trabajador"
    GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter


    GridEX1.Columns("Concepto").Width = 2000
    GridEX1.Columns("Concepto").Caption = "Concepto"
    GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter



    GridEX1.Columns("Apellido_Paterno").Width = 1500
    GridEX1.Columns("Apellido_Paterno").Caption = "ApellPaterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Materno").Width = 1500
    GridEX1.Columns("Apellido_Materno").Caption = "ApellMaterno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Importe").Width = 1000
    GridEX1.Columns("Importe").Caption = "Concepto"
    GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter



    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Unload Me
End Sub
