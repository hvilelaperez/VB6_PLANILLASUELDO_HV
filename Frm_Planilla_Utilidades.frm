VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Planilla_Utilidades 
   Caption         =   "Detalle Cuotas Prestamo"
   ClientHeight    =   2970
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7920
   LinkTopic       =   "Form1"
   ScaleHeight     =   2970
   ScaleWidth      =   7920
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2670
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   6315
      Begin GridEX20.GridEX GridEX1 
         Height          =   2430
         Left            =   150
         TabIndex        =   1
         Top             =   285
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   4286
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
         Column(1)       =   "Frm_Planilla_Utilidades.frx":0000
         Column(2)       =   "Frm_Planilla_Utilidades.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Planilla_Utilidades.frx":016C
         FormatStyle(2)  =   "Frm_Planilla_Utilidades.frx":02A4
         FormatStyle(3)  =   "Frm_Planilla_Utilidades.frx":0354
         FormatStyle(4)  =   "Frm_Planilla_Utilidades.frx":0408
         FormatStyle(5)  =   "Frm_Planilla_Utilidades.frx":04E0
         FormatStyle(6)  =   "Frm_Planilla_Utilidades.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Planilla_Utilidades.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   6435
      TabIndex        =   2
      Top             =   135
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
End
Attribute VB_Name = "Frm_Planilla_Utilidades"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public stipo_trabajador As String
Public scod_trabajador  As String
Public ssec             As String
Public Snombres         As String
Public scod_fabrica  As String
Public stip_emp  As String

'Califica si es pase a planilla temporal solo para el pago o es a la planilla normal
Public TipoPaseTemporal As Boolean

Private Sub Form_Load()
Dim sSeguridad As String
   
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'FunctButt1.FunctionsUser = sSeguridad


End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "SELECCIONAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Plantilla_Utilidad.txtnumero = GridEX1.Value(GridEX1.Columns("NUM_CORRE_PLANILLA").Index)
    Frm_Plantilla_Utilidad.txtdesnum = GridEX1.Value(GridEX1.Columns("NOM_PLANILLA").Index)
    
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Ingreso_Cuotas.Txt_Codigo = stipo_trabajador + scod_trabajador
    Frm_Ingreso_Cuotas.Txt_Apellidos_Nombres = Snombres
    Frm_Ingreso_Cuotas.stipo_trabajador = stipo_trabajador
    Frm_Ingreso_Cuotas.scod_trabajador = scod_trabajador
    Frm_Ingreso_Cuotas.scod_fabrica = scod_fabrica
    Frm_Ingreso_Cuotas.ssec = ssec
    Frm_Ingreso_Cuotas.Txt_Sec = ssec
    Frm_Ingreso_Cuotas.Saccion = "U"
    Frm_Ingreso_Cuotas.Txt_Cuota.Enabled = False
    Frm_Ingreso_Cuotas.Txt_Cuota = GridEX1.Value(GridEX1.Columns("Cuota").Index)
    Frm_Ingreso_Cuotas.Txt_Monto = GridEX1.Value(GridEX1.Columns("Monto").Index)
    Frm_Ingreso_Cuotas.Txt_Observaciones = GridEX1.Value(GridEX1.Columns("Observaciones").Index)
    
    
    
    If GridEX1.Value(GridEX1.Columns("COD_TIPO_PERIODO").Index) = "S" Then
        Frm_Ingreso_Cuotas.txtAnhioSem = GridEX1.Value(GridEX1.Columns("Ano").Index)
        Frm_Ingreso_Cuotas.txtSemana = GridEX1.Value(GridEX1.Columns("Mes").Index)
        Frm_Ingreso_Cuotas.fra_ano.Visible = False
        Frm_Ingreso_Cuotas.fraSemana.Visible = True
    End If
    
    If GridEX1.Value(GridEX1.Columns("COD_TIPO_PERIODO").Index) = "M" Then
        Frm_Ingreso_Cuotas.DTPicker1 = "01" + "/" + GridEX1.Value(GridEX1.Columns("Mes").Index) + "/" + GridEX1.Value(GridEX1.Columns("Ano").Index)
        Frm_Ingreso_Cuotas.fra_ano.Visible = True
        Frm_Ingreso_Cuotas.fraSemana.Visible = False
    End If
    Frm_Ingreso_Cuotas.Cbo_Tipopago.Enabled = False
    BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Tipo_Pago").Index), 1, Frm_Ingreso_Cuotas.Cbo_Tipopago
    BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index), 1, Frm_Ingreso_Cuotas.Cbo_Clase
    Frm_Ingreso_Cuotas.Show 1
    

    mostrar
Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    ELIMINAR
    mostrar
Case "SALIR"
    Unload Me



End Select
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

If Not TipoPaseTemporal Then
    strSQL = "RH_MUESTRA_TIPOS_PLANILLA_UTILIDADES '" & scod_fabrica & "','" & stip_emp & "'"
Else
    strSQL = "RH_MUESTRA_TIPO_PLANILLA_TEMPORAL_UTILIDAD '" & scod_fabrica & "','" & stip_emp & "'"
End If

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


GridEX1.Columns("NUM_CORRE_PLANILLA").Width = 900
GridEX1.Columns("NUM_CORRE_PLANILLA").Caption = "CodPlanilla"
GridEX1.Columns("NUM_CORRE_PLANILLA").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("NOM_PLANILLA").Width = 5000
GridEX1.Columns("NOM_PLANILLA").Caption = "Descripcion"
GridEX1.Columns("NOM_PLANILLA").HeaderAlignment = jgexAlignCenter
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub ELIMINAR()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar La Cuota De Este Trabajador"
    
    If MsgBox("Eliminar Esta Cuota Del Trabajador ", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Prestamo_Personal_Detalle 'D','" & scod_fabrica & "','" & stipo_trabajador & "','" & scod_trabajador & "','" & ssec & "','" & GridEX1.Value(GridEX1.Columns("Cuota").Index) & "','','','','" & GridEX1.Value(GridEX1.Columns("Monto").Index) & _
    "','',''"
 
    ExecuteSQL cCONNECT, strSQL
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub


Private Sub GridEX1_DblClick()
    Frm_Plantilla_Utilidad.txtnumero = GridEX1.Value(GridEX1.Columns("NUM_CORRE_PLANILLA").Index)
    Frm_Plantilla_Utilidad.txtdesnum = GridEX1.Value(GridEX1.Columns("NOM_PLANILLA").Index)
    Unload Me
End Sub
