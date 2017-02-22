VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Detalle_DescansoFisico 
   Caption         =   "Desanso Fisico"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10260
   LinkTopic       =   "Form1"
   ScaleHeight     =   4545
   ScaleWidth      =   10260
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   615
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   8895
      Begin VB.TextBox Txt_Periodo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4230
         TabIndex        =   0
         Top             =   180
         Width           =   975
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   405
         Left            =   7560
         TabIndex        =   1
         Top             =   120
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   714
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   400
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Periodo :"
         Height          =   195
         Left            =   3390
         TabIndex        =   6
         Top             =   180
         Width           =   735
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2310
      Left            =   9000
      TabIndex        =   4
      Top             =   720
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"Frm_Detalle_DescansoFisico.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3855
      Left            =   0
      TabIndex        =   2
      Top             =   600
      Width           =   9015
      Begin GridEX20.GridEX GridEX1 
         Height          =   3615
         Left            =   45
         TabIndex        =   3
         Top             =   240
         Width           =   8895
         _ExtentX        =   15690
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
         Column(1)       =   "Frm_Detalle_DescansoFisico.frx":012C
         Column(2)       =   "Frm_Detalle_DescansoFisico.frx":01F4
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_DescansoFisico.frx":0298
         FormatStyle(2)  =   "Frm_Detalle_DescansoFisico.frx":03D0
         FormatStyle(3)  =   "Frm_Detalle_DescansoFisico.frx":0480
         FormatStyle(4)  =   "Frm_Detalle_DescansoFisico.frx":0534
         FormatStyle(5)  =   "Frm_Detalle_DescansoFisico.frx":060C
         FormatStyle(6)  =   "Frm_Detalle_DescansoFisico.frx":06C4
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_DescansoFisico.frx":07A4
      End
   End
End
Attribute VB_Name = "Frm_Detalle_DescansoFisico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_fabrica As String
Public stip_trabajador As String
Public Stip_Planilla As String
Public scod_trabajador As String
Public sPeriodo As String
Public destrabajador As String
Public Sec_Periodo  As Integer



Public Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Frm_Adiciona_Descanso.Txt_Trabajador = destrabajador
    Frm_Adiciona_Descanso.Txt_Codigo = stip_trabajador + scod_trabajador
    Frm_Adiciona_Descanso.Txt_Periodo = Txt_Periodo.Text
    Frm_Adiciona_Descanso.scod_fabrica = scod_fabrica
    Frm_Adiciona_Descanso.Stip_Planilla = stip_trabajador
    Frm_Adiciona_Descanso.stip_trabajador = stip_trabajador
    Frm_Adiciona_Descanso.scod_trabajador = scod_trabajador
    
    Frm_Adiciona_Descanso.Sec_Periodo = Sec_Periodo
    
    Frm_Adiciona_Descanso.Sec = 0
    Frm_Adiciona_Descanso.sPeriodo = Txt_Periodo
    Frm_Adiciona_Descanso.Saccion = "I"
    Frm_Adiciona_Descanso.Show 1
    mostrar
Case "MODIFICAR"
If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Adiciona_Descanso.Txt_Trabajador = destrabajador
    Frm_Adiciona_Descanso.Txt_Codigo = stip_trabajador + scod_trabajador
    Frm_Adiciona_Descanso.Txt_Periodo = Txt_Periodo.Text
    Frm_Adiciona_Descanso.DtInicio = GridEX1.Value(GridEX1.Columns("fec_inicio").Index)
    Frm_Adiciona_Descanso.Sec = GridEX1.Value(GridEX1.Columns("Sec").Index)
    Frm_Adiciona_Descanso.DtHasta = GridEX1.Value(GridEX1.Columns("Fec_Fin").Index)
    Frm_Adiciona_Descanso.Txt_Observaciones = GridEX1.Value(GridEX1.Columns("observaciones").Index)
    Frm_Adiciona_Descanso.scod_fabrica = scod_fabrica
    Frm_Adiciona_Descanso.Stip_Planilla = stip_trabajador
    Frm_Adiciona_Descanso.stip_trabajador = stip_trabajador
    Frm_Adiciona_Descanso.scod_trabajador = scod_trabajador
    Frm_Adiciona_Descanso.Sec_Periodo = GridEX1.Value(GridEX1.Columns("SecPeriodo").Index)
    Frm_Adiciona_Descanso.sPeriodo = sPeriodo
    Frm_Adiciona_Descanso.Saccion = "U"
    Frm_Adiciona_Descanso.Show 1
    mostrar
Case "ELIMINAR"
If GridEX1.RowCount = 0 Then Exit Sub
    ELIMINAR
Case "SALIR"
    Unload Me
End Select
End Sub

Public Sub mostrar1()

On Error GoTo Fin

strSQL = "Rh_Muestra_Descanso_Fisico_Trabajador '" & scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & "','" & Txt_Periodo.Text & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_Fabrica").Width = 0
      
GridEX1.Columns("Codigo").Width = 1000
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("SecPeriodo").Width = 500
GridEX1.Columns("SecPeriodo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Trabajador").Width = 2200
GridEX1.Columns("Trabajador").Caption = "Apellidos y Nombres"
GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter

    
GridEX1.Columns("fec_inicio").Width = 1000
GridEX1.Columns("fec_inicio").Caption = "Finicio"
GridEX1.Columns("fec_inicio").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Fec_Fin").Width = 1000
GridEX1.Columns("Fec_Fin").Caption = "FecFin"
GridEX1.Columns("Fec_Fin").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Sec").Width = 500
GridEX1.Columns("Sec").Caption = "Sec"
GridEX1.Columns("Sec").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Periodo").Width = 500
GridEX1.Columns("Periodo").Caption = "Sec"
GridEX1.Columns("Periodo").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Dias").Width = 600
GridEX1.Columns("Dias").Caption = "Dias"
GridEX1.Columns("Dias").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("observaciones").Width = 2000
GridEX1.Columns("observaciones").Caption = "observaciones"
GridEX1.Columns("observaciones").HeaderAlignment = jgexAlignCenter
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Public Sub mostrar()

On Error GoTo Fin

strSQL = "Rh_Muestra_Descanso_Fisico_Trabajador '" & scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & "','" & Me.Txt_Periodo & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_Fabrica").Width = 0
      
GridEX1.Columns("Codigo").Width = 1000
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Trabajador").Width = 2200
GridEX1.Columns("Trabajador").Caption = "Apellidos y Nombres"
GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter

    
GridEX1.Columns("fec_inicio").Width = 1000
GridEX1.Columns("fec_inicio").Caption = "Finicio"
GridEX1.Columns("fec_inicio").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Fec_Fin").Width = 1000
GridEX1.Columns("Fec_Fin").Caption = "FecFin"
GridEX1.Columns("Fec_Fin").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Sec").Width = 500
GridEX1.Columns("Sec").Caption = "Sec"
GridEX1.Columns("Sec").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Periodo").Width = 500
GridEX1.Columns("Periodo").Caption = "Sec"
GridEX1.Columns("Periodo").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Dias").Width = 600
GridEX1.Columns("Dias").Caption = "Dias"
GridEX1.Columns("Dias").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("observaciones").Width = 2000
GridEX1.Columns("observaciones").Caption = "observaciones"
GridEX1.Columns("observaciones").HeaderAlignment = jgexAlignCenter
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub ELIMINAR()
Dim SQL As String
On Error GoTo hand
    Saccion = "D"
   sTit = "Eliminar Este periodo De Vacaciones"
    
   If MsgBox("Eliminar Este periodo De Vacaciones...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
  
    SQL = "Rh_Up_Descanso_Fisico_Vacaciones 'D','" & scod_fabrica & "','" & stip_trabajador & "','" & stip_trabajador & "','" & _
    scod_trabajador & "','" & sPeriodo & "','" & GridEX1.Value(GridEX1.Columns("Secperiodo").Index) & "','" & GridEX1.Value(GridEX1.Columns("Sec").Index) & "','','',''"
        
    Call ExecuteSQL(cCONNECT, SQL)
   mostrar
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "ASIGNAR_MAQUINA"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

mostrar1

End Sub

Private Sub Txt_Periodo_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    FunctButt2.SetFocus
End If
End Sub
