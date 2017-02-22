VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Detalle_Conceptos 
   Caption         =   "Detalle Conceptos Fijos"
   ClientHeight    =   3690
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9750
   LinkTopic       =   "Form1"
   ScaleHeight     =   3690
   ScaleWidth      =   9750
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2310
      Left            =   8400
      TabIndex        =   2
      Top             =   105
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"Frm_Detalle_Conceptos.frx":0000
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
      Width           =   8295
      Begin GridEX20.GridEX GridEX1 
         Height          =   3255
         Left            =   75
         TabIndex        =   1
         Top             =   195
         Width           =   8055
         _ExtentX        =   14208
         _ExtentY        =   5741
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Detalle_Conceptos.frx":012C
         Column(2)       =   "Frm_Detalle_Conceptos.frx":01F4
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_Conceptos.frx":0298
         FormatStyle(2)  =   "Frm_Detalle_Conceptos.frx":03D0
         FormatStyle(3)  =   "Frm_Detalle_Conceptos.frx":0480
         FormatStyle(4)  =   "Frm_Detalle_Conceptos.frx":0534
         FormatStyle(5)  =   "Frm_Detalle_Conceptos.frx":060C
         FormatStyle(6)  =   "Frm_Detalle_Conceptos.frx":06C4
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_Conceptos.frx":07A4
      End
   End
End
Attribute VB_Name = "Frm_Detalle_Conceptos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sTipo           As String
Public scod_fabrica    As String
Public Stip_Planilla   As String
Public stip_trabajador As String
Public scod_trabajador  As String
Dim strSQL As String


Private Sub Form_Load()

Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        Frm_Ingreso_ConceptosFijos.sTipo = sTipo
        Frm_Ingreso_ConceptosFijos.Saccion = "I"
        Frm_Ingreso_ConceptosFijos.scod_fabrica = scod_fabrica
        Frm_Ingreso_ConceptosFijos.stip_trabajador = stip_trabajador
        Frm_Ingreso_ConceptosFijos.scod_trabajador = scod_trabajador
        Frm_Ingreso_ConceptosFijos.Show 1
        mostrar
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        ELIMINAR
        mostrar
        
    Case "MODIFICAR"
        Frm_Ingreso_ConceptosFijos.sTipo = sTipo
        Frm_Ingreso_ConceptosFijos.Saccion = "U"
        Frm_Ingreso_ConceptosFijos.scod_fabrica = scod_fabrica
        Frm_Ingreso_ConceptosFijos.stip_trabajador = stip_trabajador
        Frm_Ingreso_ConceptosFijos.scod_trabajador = scod_trabajador
        Frm_Ingreso_ConceptosFijos.Txt_Concepto = Right(GridEX1.Value(GridEX1.Columns("Concepto").Index), 2)
        strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipos_Concepto_Planilla WHERE Tip_Concepto = '" & Left(GridEX1.Value(GridEX1.Columns("Concepto").Index), 1) & "'"
        Frm_Ingreso_ConceptosFijos.Txt_Des_Tipo = Trim(DevuelveCampo(strSQL, cCONNECT))
        Frm_Ingreso_ConceptosFijos.Txt_Desconcepto = GridEX1.Value(GridEX1.Columns("Descripcion").Index)
        
        Frm_Ingreso_ConceptosFijos.Txt_Tipo_Concepto = Left(GridEX1.Value(GridEX1.Columns("Concepto").Index), 1)
        Frm_Ingreso_ConceptosFijos.Txt_Importe = GridEX1.Value(GridEX1.Columns("Importe").Index)
        Frm_Ingreso_ConceptosFijos.DTPicker1 = GridEX1.Value(GridEX1.Columns("Fec_Vigencia").Index)
        Frm_Ingreso_ConceptosFijos.DTPicker1.Enabled = False
        Frm_Ingreso_ConceptosFijos.Show 1
        mostrar
        
    Case "SALIR"
        Unload Me

End Select
End Sub
Public Sub mostrar()
On Error GoTo Fin

   strSQL = "RH_MUESTRA_CONCEPTOS_FIJOS_TRABAJADOR '" & scod_fabrica & "','" & Stip_Planilla & "','" & stip_trabajador & "','" & scod_trabajador & "'"

   Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
   GridEX1.Columns("Codigo").Width = 800
   GridEX1.Columns("Codigo").Caption = "Codigo"
   GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("COD_FABRICA").Width = 800
   GridEX1.Columns("COD_FABRICA").Caption = "Fabrica"
   GridEX1.Columns("COD_FABRICA").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Concepto").Width = 800
   GridEX1.Columns("Concepto").Caption = "Concepto"
   GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter
   
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub ELIMINAR()
Dim SQL As String
On Error GoTo hand
    
   Saccion = "D"
   sTit = "Eliminar Este Concepto Fijo del Trabajador"
    
   If MsgBox("Desea Eliminar Concepto Fijo Trabajador...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    strSQL = "EXEC RH_UP_CONCEPTOS_FIJOS '" & Saccion & "','" & scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & _
    "','" & Left(GridEX1.Value(GridEX1.Columns("Concepto").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Concepto").Index), 2) & "','" & Format(GridEX1.Value(GridEX1.Columns("Fec_Vigencia").Index), "dd/mm/yyyy") & "',0,'" & vusu & "','" & ComputerName & "'"
 
    Call ExecuteSQL(cCONNECT, strSQL)
   
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "CONCEPTOS FIJOS"
End Sub

Sub AUTORIZAR()
Dim SQL As String
On Error GoTo hand
    
   Saccion = "A"
   sTit = "Autorizar Este Concepto Fijo del Trabajador"
    
   If MsgBox("Desea Autorizar el Concepto Fijo del Trabajador...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    strSQL = "EXEC RH_UP_CONCEPTOS_FIJOS_TMP '" & Saccion & "','" & scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & _
    "','" & Left(GridEX1.Value(GridEX1.Columns("Concepto").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Concepto").Index), 2) & "','" & Format(GridEX1.Value(GridEX1.Columns("Fec_Vigencia").Index), "dd/mm/yyyy") & "',0,'" & vusu & "','" & ComputerName & "'"

    Call ExecuteSQL(cCONNECT, strSQL)
   
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "CONCEPTOS FIJOS"
End Sub

