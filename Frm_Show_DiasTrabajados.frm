VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Show_DiasTrabajados 
   Caption         =   "Detalle Dias Trabajados"
   ClientHeight    =   4230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7470
   LinkTopic       =   "Form1"
   ScaleHeight     =   4230
   ScaleWidth      =   7470
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   3240
      TabIndex        =   1
      Top             =   3720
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
      Height          =   3615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7455
      Begin GridEX20.GridEX GridEX1 
         Height          =   3375
         Left            =   75
         TabIndex        =   2
         Top             =   120
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   5953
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
         Column(1)       =   "Frm_Show_DiasTrabajados.frx":0000
         Column(2)       =   "Frm_Show_DiasTrabajados.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Show_DiasTrabajados.frx":016C
         FormatStyle(2)  =   "Frm_Show_DiasTrabajados.frx":02A4
         FormatStyle(3)  =   "Frm_Show_DiasTrabajados.frx":0354
         FormatStyle(4)  =   "Frm_Show_DiasTrabajados.frx":0408
         FormatStyle(5)  =   "Frm_Show_DiasTrabajados.frx":04E0
         FormatStyle(6)  =   "Frm_Show_DiasTrabajados.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Show_DiasTrabajados.frx":0678
      End
   End
End
Attribute VB_Name = "Frm_Show_DiasTrabajados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Stip_trabajador As String
Public Scod_trabajador As String
Public ano As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "SALIR"
        Unload Me

End Select
End Sub

Public Sub mostrar(valor As Integer)
On Error GoTo Fin
If valor = 1 Then
    strSQL = "Rh_Muestra_Detalle_Vacaciones_Trabajador '" & Stip_trabajador & "','" & Scod_trabajador & "','" & ano & "'"
End If

If valor = 2 Then
    strSQL = "Rh_Muestra_Detalle_Subsidio_Trabajador '" & Stip_trabajador & "','" & Scod_trabajador & "','" & ano & "'"
End If

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    Frm_Show_DiasTrabajados.Caption = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
      
    GridEX1.Columns("Dias_Trabajados").Width = 800
    GridEX1.Columns("Dias_Trabajados").Caption = "Dias"
    GridEX1.Columns("Dias_Trabajados").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Ano").Width = 800
    GridEX1.Columns("Ano").Caption = "Año"
    GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Mes").Width = 800
    GridEX1.Columns("Mes").Caption = "Mes"
    GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Dias_Trabajados").Width = 800
    GridEX1.Columns("Dias_Trabajados").Caption = "Dias"
    GridEX1.Columns("Dias_Trabajados").HeaderAlignment = jgexAlignCenter
    
    
    
    
    GridEX1.Columns("fec_ingreso").Width = 1000
    GridEX1.Columns("fec_ingreso").Caption = "Fec Ingreso"
    GridEX1.Columns("fec_ingreso").HeaderAlignment = jgexAlignCenter
    
    
    
    GridEX1.Columns("Concepto").Width = 2500
    GridEX1.Columns("Concepto").Caption = "Concepto"
    GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Tip_Concepto").Width = 0
    GridEX1.Columns("Cod_Concepto").Width = 0
    
    
    GridEX1.Columns("Apellido_Paterno").Width = 0
    GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Apellido_Materno").Width = 0
    GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
  
    GridEX1.Columns("Nombre_Trabajador").Width = 0
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter

    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


