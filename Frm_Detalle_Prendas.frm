VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Detalle_Prendas 
   Caption         =   "Detalle Saldos Prendas vs Dscto."
   ClientHeight    =   5115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   LinkTopic       =   "Form1"
   ScaleHeight     =   5115
   ScaleWidth      =   11475
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin GridEX20.GridEX GridEX1 
         Height          =   4335
         Left            =   75
         TabIndex        =   1
         Top             =   120
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   7646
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
         Column(1)       =   "Frm_Detalle_Prendas.frx":0000
         Column(2)       =   "Frm_Detalle_Prendas.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_Prendas.frx":016C
         FormatStyle(2)  =   "Frm_Detalle_Prendas.frx":02A4
         FormatStyle(3)  =   "Frm_Detalle_Prendas.frx":0354
         FormatStyle(4)  =   "Frm_Detalle_Prendas.frx":0408
         FormatStyle(5)  =   "Frm_Detalle_Prendas.frx":04E0
         FormatStyle(6)  =   "Frm_Detalle_Prendas.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_Prendas.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   8880
      TabIndex        =   2
      Top             =   4560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Detalle_Prendas.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_Detalle_Prendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public stipo_trabajador As String
Public scod_trabajador  As String
Public ssec             As String
Public Snombres         As String
Public scod_fabrica  As String
Dim rposi As Boolean
Dim clave As String
Dim strSQL As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Reporte

Case "SALIR"
    Unload Me

End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sMes As String, sano As String
Dim SSemana As String, SFECHA As String
Dim strabajador As String, sempresa As String
        
    strSQL = "SELECT RTRIM(Nombre_Trabajador)+' '+ Apellido_Paterno +' '+ Apellido_Materno FROM dbo.TG_Operario WHERE Cod_Fabrica='" & scod_fabrica & "' AND Tip_Trabajador='" & stipo_trabajador & "' AND Cod_Trabajador='" & scod_trabajador & "'"
    strabajador = Trim(DevuelveCampo(strSQL, cCONNECT))
        
    strSQL = "SELECT Nom_Fabrica FROM TG_Empresa where cod_fabrica='" & scod_fabrica & "'"
    sempresa = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open App.Path & "\RptDetallePrendas.XLT"

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", scod_fabrica, stipo_trabajador, scod_trabajador, strabajador, cCONNECT, sempresa
    
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub mostrar()
On Error GoTo Fin

 
strSQL = "rh_ver_detalle_boletas_descuentos_prendas_saldos '" & scod_fabrica & "','" & stipo_trabajador & "','" & scod_trabajador & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Boleta").Width = 1500


GridEX1.Columns("Num_Prendas_Venta").Width = 800
GridEX1.Columns("Num_Prendas_Venta").Caption = "Num.Prendas"

GridEX1.Columns("Num_MovStk").Width = 1200
GridEX1.Columns("Num_MovStk").Caption = "Num.MovStk"

GridEX1.Columns("Fecha").Width = 1200

GridEX1.Columns("Venta").Width = 1000

GridEX1.Columns("Descuento").Width = 1000

GridEX1.Columns("Descripcion").Width = 1500

GridEX1.Columns("Saldo").Width = 1000

GridEX1.Columns("Id").Width = 1000
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

