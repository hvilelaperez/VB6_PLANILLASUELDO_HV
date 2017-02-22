VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "gridex20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_ShowDetalleLiqui 
   Caption         =   "Form1"
   ClientHeight    =   3930
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10965
   LinkTopic       =   "Form1"
   ScaleHeight     =   3930
   ScaleWidth      =   10965
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3975
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   9615
      Begin GridEX20.GridEX GridEX1 
         Height          =   3735
         Left            =   0
         TabIndex        =   2
         Top             =   120
         Width           =   9495
         _ExtentX        =   16748
         _ExtentY        =   6588
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_ShowDetalleLiqui.frx":0000
         Column(2)       =   "Frm_ShowDetalleLiqui.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowDetalleLiqui.frx":016C
         FormatStyle(2)  =   "Frm_ShowDetalleLiqui.frx":02A4
         FormatStyle(3)  =   "Frm_ShowDetalleLiqui.frx":0354
         FormatStyle(4)  =   "Frm_ShowDetalleLiqui.frx":0408
         FormatStyle(5)  =   "Frm_ShowDetalleLiqui.frx":04E0
         FormatStyle(6)  =   "Frm_ShowDetalleLiqui.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowDetalleLiqui.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1110
      Left            =   9720
      TabIndex        =   0
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1958
      Custom          =   $"Frm_ShowDetalleLiqui.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_ShowDetalleLiqui"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sTipo As String
Public snum_corre_Asiento As String
Public snum_corre As String
Public sTip_Concepto As String
Public sCod_Concepto As String
Public sEmpresa As String
Public sreg As Integer
Public Ano As String
Public Mes As String
Public semana As String
Public strSQL As String
Public Codigo As String
Public Descripcion As String

Public nomFabrica As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
        Reporte
Case "SALIR"
    Unload Me
End Select
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

    strSQL = "RH_SM_MUESTRA_DETALLE_CONCEPTOS_LIQUIDACIONES '" & Ano & "','" & Mes & "','" & semana & "','" & sTipo & "','" & sTip_Concepto & "','" & sCod_Concepto & "','" & sEmpresa & "','" & vusu & "'"


    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("Cod_Fabrica").Width = 0
    
    
    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Paterno").Width = 1500
    GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Apellido_Materno").Width = 1500
    GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Nombre_Trabajador").Width = 1700
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Importe").Width = 800
    GridEX1.Columns("Importe").Caption = "Importe"
    GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter
        

    

    
    GridEX1.Columns("Centro").Width = 2200
    GridEX1.Columns("Centro").Caption = "Centro Costo"
    GridEX1.Columns("Centro").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cod_CenCost").Width = 0
    GridEX1.Columns("Tip_Trabajador").Width = 0
    GridEX1.Columns("Cod_Trabajador").Width = 0

    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC RH_Up_Actualiza_Subsidio '" & sTipo & "','" & snum_corre & "','002','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & _
"','" & sTip_Concepto & "','" & sCod_Concepto & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)
Fra_Modificar.Visible = False
          
Exit Sub
hand:
    ErrorHandler Err, "Dias Compensados"
End Sub


Sub Reporte()

Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion



    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptDetallePorCentroDeCosto.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, CStr(sEmpresa), CStr(sTipo), CStr(Ano), CStr(Mes), CStr(nomFabrica), CStr(grati), CStr(cCONNECT)
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub


