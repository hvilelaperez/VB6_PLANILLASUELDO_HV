VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Detalle_Feriados 
   Caption         =   "Desanso Fisico"
   ClientHeight    =   3855
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10260
   LinkTopic       =   "Form1"
   ScaleHeight     =   3855
   ScaleWidth      =   10260
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1710
      Left            =   9000
      TabIndex        =   2
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   3016
      Custom          =   $"Frm_Detalle_Feriados.frx":0000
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
      TabIndex        =   0
      Top             =   0
      Width           =   9015
      Begin GridEX20.GridEX GridEX1 
         Height          =   3615
         Left            =   50
         TabIndex        =   1
         Top             =   120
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
         Column(1)       =   "Frm_Detalle_Feriados.frx":00DE
         Column(2)       =   "Frm_Detalle_Feriados.frx":01A6
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_Feriados.frx":024A
         FormatStyle(2)  =   "Frm_Detalle_Feriados.frx":0382
         FormatStyle(3)  =   "Frm_Detalle_Feriados.frx":0432
         FormatStyle(4)  =   "Frm_Detalle_Feriados.frx":04E6
         FormatStyle(5)  =   "Frm_Detalle_Feriados.frx":05BE
         FormatStyle(6)  =   "Frm_Detalle_Feriados.frx":0676
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_Feriados.frx":0756
      End
   End
End
Attribute VB_Name = "Frm_Detalle_Feriados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Scod_Fabrica As String
Public Stip_Trabajador As String
Public Stip_Planilla As String
Public Scod_Trabajador As String
Public Speriodo As String
Public destrabajador As String

Private Sub Form_Load()
mostrar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Frm_Adiciona_Descanso.Txt_Trabajador = destrabajador
    Frm_Adiciona_Descanso.Txt_Codigo = Stip_Trabajador + Scod_Trabajador
    Frm_Adiciona_Descanso.Txt_Periodo = Speriodo
    Frm_Adiciona_Descanso.Scod_Fabrica = Scod_Fabrica
    Frm_Adiciona_Descanso.Stip_Planilla = Stip_Trabajador
    Frm_Adiciona_Descanso.Stip_Trabajador = Stip_Trabajador
    Frm_Adiciona_Descanso.Scod_Trabajador = Scod_Trabajador
    Frm_Adiciona_Descanso.Sec = 0
    Frm_Adiciona_Descanso.Speriodo = Speriodo
    Frm_Adiciona_Descanso.Saccion = "I"
    Frm_Adiciona_Descanso.Show 1
    mostrar
Case "MODIFICAR"
If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Adiciona_Descanso.Txt_Trabajador = destrabajador
    Frm_Adiciona_Descanso.Txt_Codigo = Stip_Trabajador + Scod_Trabajador
    Frm_Adiciona_Descanso.Txt_Periodo = Speriodo
    Frm_Adiciona_Descanso.DtInicio = GridEX1.Value(GridEX1.Columns("fec_inicio").Index)
    Frm_Adiciona_Descanso.Sec = GridEX1.Value(GridEX1.Columns("Sec").Index)
    Frm_Adiciona_Descanso.DtHasta = GridEX1.Value(GridEX1.Columns("Fec_Fin").Index)
    Frm_Adiciona_Descanso.Txt_Observaciones = GridEX1.Value(GridEX1.Columns("observaciones").Index)
    Frm_Adiciona_Descanso.Scod_Fabrica = Scod_Fabrica
    Frm_Adiciona_Descanso.Stip_Planilla = Stip_Trabajador
    Frm_Adiciona_Descanso.Stip_Trabajador = Stip_Trabajador
    Frm_Adiciona_Descanso.Scod_Trabajador = Scod_Trabajador
    Frm_Adiciona_Descanso.Speriodo = Speriodo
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

Public Sub mostrar()

On Error GoTo Fin

strSQL = "Rh_Muestra_Descanso_Fisico_Trabajador '" & Scod_Fabrica & "','" & Stip_Trabajador & "','" & Scod_Trabajador & "','" & Speriodo & "'"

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
Dim sql As String
On Error GoTo hand
    Saccion = "D"
   sTit = "Eliminar Este periodo De Vacaciones"
    
   If MsgBox("Eliminar Este periodo De Vacaciones...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
  
    sql = "Rh_Up_Descanso_Fisico_Vacaciones 'D','" & Scod_Fabrica & "','" & Stip_Trabajador & "','" & Stip_Trabajador & "','" & _
    Scod_Trabajador & "','" & Speriodo & "','" & GridEX1.Value(GridEX1.Columns("Sec").Index) & "','','',''"
        
    Call ExecuteSQL(cCONNECT, sql)
   mostrar
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "ASIGNAR_MAQUINA"
End Sub




