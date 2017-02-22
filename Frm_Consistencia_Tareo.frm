VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Consistencia_Tareo 
   Caption         =   "Consistencia Tareo"
   ClientHeight    =   4905
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9885
   LinkTopic       =   "Form1"
   ScaleHeight     =   4905
   ScaleWidth      =   9885
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3712
      TabIndex        =   2
      Top             =   4200
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Consistencia_Tareo.frx":0000
      Orientacion     =   0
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
      Width           =   9855
      Begin GridEX20.GridEX GridEX1 
         Height          =   3735
         Left            =   75
         TabIndex        =   1
         Top             =   120
         Width           =   9735
         _ExtentX        =   17171
         _ExtentY        =   6588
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
         Column(1)       =   "Frm_Consistencia_Tareo.frx":0090
         Column(2)       =   "Frm_Consistencia_Tareo.frx":0158
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Consistencia_Tareo.frx":01FC
         FormatStyle(2)  =   "Frm_Consistencia_Tareo.frx":0334
         FormatStyle(3)  =   "Frm_Consistencia_Tareo.frx":03E4
         FormatStyle(4)  =   "Frm_Consistencia_Tareo.frx":0498
         FormatStyle(5)  =   "Frm_Consistencia_Tareo.frx":0570
         FormatStyle(6)  =   "Frm_Consistencia_Tareo.frx":0628
         ImageCount      =   0
         PrinterProperties=   "Frm_Consistencia_Tareo.frx":0708
      End
   End
End
Attribute VB_Name = "Frm_Consistencia_Tareo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_fabrica As String
Public Stip_planilla As String
Public Snum_corre_planilla As String

Public sFABRICA As String
Public sPLANILLA As String
Public sANO_MES As String

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

strSQL = "RH_Consistencia_Calculo '" & scod_fabrica & "','" & Stip_planilla & "','" & Snum_corre_planilla & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_Fabrica").Visible = False

GridEX1.Columns("Codigo").Width = 700
GridEX1.Columns("Codigo").Caption = "Codigo"

GridEX1.Columns("Apellido_Paterno").Width = 1200
GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"

GridEX1.Columns("Apellido_Materno").Width = 1300
GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"

GridEX1.Columns("Nombre_Trabajador").Width = 1500
GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"

GridEX1.Columns("Total_Ingresos").Width = 900
GridEX1.Columns("Total_Ingresos").Caption = "Ingresos"

GridEX1.Columns("Total_Egresos").Width = 900
GridEX1.Columns("Total_Egresos").Caption = "Egresos"

GridEX1.Columns("Total_Aportes_Patrono").Width = 900
GridEX1.Columns("Total_Aportes_Patrono").Caption = "Patrono"

GridEX1.Columns("Importe").Width = 900
GridEX1.Columns("Importe").Caption = "Sueldo"

GridEX1.Columns("Observaciones").Width = 1300
GridEX1.Columns("Observaciones").Caption = "Observaciones"

    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR": Imprimir
        Case "SALIR": Unload Me
    End Select
End Sub


Private Sub Imprimir()
  On Error GoTo ERROR
      
   If GridEX1.ADORecordset.RecordCount > 0 Then
        Dim oo As Object, vRutaLogo As Variant
        Dim sRutaLogo As String
        Dim strSQL As String
        
        strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
                
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptPlanillaConsistenciaTareo.xlt"
        oo.DisplayAlerts = False
        oo.Visible = True
        
        oo.Run "REPORTE", CStr(sRutaLogo), GridEX1.ADORecordset, sFABRICA, sPLANILLA, sANO_MES
        Set oo = Nothing
   Else
        MsgBox "No se han encontrado datos para imprirmir....", vbInformation
   End If
   Exit Sub
   
ERROR:
    ErrorHandler Err, "[PLANILLAS] : Consistencia Tareo"
End Sub
