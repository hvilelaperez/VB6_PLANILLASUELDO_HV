VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Datos_Boleta 
   Caption         =   "Otro Datos"
   ClientHeight    =   4470
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10680
   LinkTopic       =   "Form1"
   ScaleHeight     =   4470
   ScaleWidth      =   10680
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10695
      Begin GridEX20.GridEX GridEX1 
         Height          =   3615
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   10455
         _ExtentX        =   18441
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
         Column(1)       =   "Frm_Datos_Boleta.frx":0000
         Column(2)       =   "Frm_Datos_Boleta.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Datos_Boleta.frx":016C
         FormatStyle(2)  =   "Frm_Datos_Boleta.frx":02A4
         FormatStyle(3)  =   "Frm_Datos_Boleta.frx":0354
         FormatStyle(4)  =   "Frm_Datos_Boleta.frx":0408
         FormatStyle(5)  =   "Frm_Datos_Boleta.frx":04E0
         FormatStyle(6)  =   "Frm_Datos_Boleta.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Datos_Boleta.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   0
      TabIndex        =   2
      Top             =   3960
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"Frm_Datos_Boleta.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_Datos_Boleta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_fabrica As String
Public stip_planilla As String
Public snum_corre_planilla As Integer
Public fabrica As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Frm_DatosBoletaObservaciones.fabrica = fabrica
    Frm_DatosBoletaObservaciones.scod_fabrica = scod_fabrica
    Frm_DatosBoletaObservaciones.snum_corre_planilla = snum_corre_planilla
    Frm_DatosBoletaObservaciones.stip_planilla = stip_planilla
    Frm_DatosBoletaObservaciones.Txtcod_Fabrica = scod_fabrica
    Frm_DatosBoletaObservaciones.TxtNom_Fabrica = fabrica
    Frm_DatosBoletaObservaciones.TxtTip_Trabajador = stip_planilla
    Frm_DatosBoletaObservaciones.Frame2.Enabled = True
    Frm_DatosBoletaObservaciones.saccion = "I"
    
    Frm_DatosBoletaObservaciones.Show 1
    mostrar
    

Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_DatosBoletaObservaciones.fabrica = fabrica
    Frm_DatosBoletaObservaciones.scod_fabrica = scod_fabrica
    Frm_DatosBoletaObservaciones.snum_corre_planilla = snum_corre_planilla
    Frm_DatosBoletaObservaciones.stip_planilla = stip_planilla
    Frm_DatosBoletaObservaciones.Txtcod_Fabrica = scod_fabrica
    Frm_DatosBoletaObservaciones.TxtNom_Fabrica = fabrica
    Frm_DatosBoletaObservaciones.TxtTip_Trabajador = stip_planilla
    Frm_DatosBoletaObservaciones.saccion = "U"
    Frm_DatosBoletaObservaciones.TxtCod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
    Frm_DatosBoletaObservaciones.TxtNom_Trabajador = RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)) + " " + RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)) + " " + RTrim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
    Frm_DatosBoletaObservaciones.Txt_Observaciones = GridEX1.Value(GridEX1.Columns("Observaciones").Index)
    Frm_DatosBoletaObservaciones.Txt_Ano = GridEX1.Value(GridEX1.Columns("Periodo").Index)
    
    Frm_DatosBoletaObservaciones.DTInicio = GridEX1.Value(GridEX1.Columns("Fec_Inicio_Vacaciones").Index)
    Frm_DatosBoletaObservaciones.DTFin = GridEX1.Value(GridEX1.Columns("Fec_Fin_Vacaciones").Index)
    
    Frm_DatosBoletaObservaciones.Frame2.Enabled = False
    Frm_DatosBoletaObservaciones.Show 1
    mostrar

Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_DatosBoletaObservaciones.fabrica = fabrica
    Frm_DatosBoletaObservaciones.scod_fabrica = scod_fabrica
    Frm_DatosBoletaObservaciones.snum_corre_planilla = snum_corre_planilla
    Frm_DatosBoletaObservaciones.stip_planilla = stip_planilla
    Frm_DatosBoletaObservaciones.Txtcod_Fabrica = scod_fabrica
    Frm_DatosBoletaObservaciones.TxtNom_Fabrica = fabrica
    Frm_DatosBoletaObservaciones.TxtTip_Trabajador = stip_planilla
    Frm_DatosBoletaObservaciones.Frame2.Enabled = False
    Frm_DatosBoletaObservaciones.TxtCod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
    Frm_DatosBoletaObservaciones.TxtNom_Trabajador = RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)) + " " + RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)) + " " + RTrim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
    Frm_DatosBoletaObservaciones.Txt_Observaciones = GridEX1.Value(GridEX1.Columns("Observaciones").Index)
    Frm_DatosBoletaObservaciones.Txt_Ano = GridEX1.Value(GridEX1.Columns("Periodo").Index)
    
    Frm_DatosBoletaObservaciones.DTInicio = GridEX1.Value(GridEX1.Columns("Fec_Inicio_Vacaciones").Index)
    Frm_DatosBoletaObservaciones.DTFin = GridEX1.Value(GridEX1.Columns("Fec_Fin_Vacaciones").Index)
    
    Frm_DatosBoletaObservaciones.saccion = "D"
    
    Frm_DatosBoletaObservaciones.Show 1
    mostrar
Case "SALIR"
    Unload Me

End Select
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "Rh_Sm_Muesta_Trabajadores_OtrosDatos '" & scod_fabrica & "','" & stip_planilla & "','" & snum_corre_planilla & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("Num_Corre_Planilla").Width = 0
    GridEX1.FrozenColumns = 7
    
    GridEX1.Columns("Tip_Planilla").Width = 1000
    GridEX1.Columns("Tip_Planilla").Caption = "Planilla"
    GridEX1.Columns("Tip_Planilla").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cod_Fabrica").Width = 800
    GridEX1.Columns("Cod_Fabrica").Caption = "Fabrica"
    GridEX1.Columns("Cod_Fabrica").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Num_corre_planilla").Width = 0
    GridEX1.Columns("Num_corre_planilla").Caption = "Num_Corre"
    GridEX1.Columns("Num_corre_planilla").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Codigo").Width = 700
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Paterno").Width = 1600
    GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter


    GridEX1.Columns("Apellido_Materno").Width = 1500
    GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter


    GridEX1.Columns("Nombre_Trabajador").Width = 2000
    GridEX1.Columns("Nombre_Trabajador").Caption = "Apell Materno"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter

    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


