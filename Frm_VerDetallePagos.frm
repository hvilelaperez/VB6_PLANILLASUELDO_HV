VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm_VerDetallePagos 
   Caption         =   "Detalle Pagos"
   ClientHeight    =   3270
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8685
   LinkTopic       =   "Form1"
   ScaleHeight     =   3270
   ScaleWidth      =   8685
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX1 
      Height          =   3135
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   8415
      _ExtentX        =   14843
      _ExtentY        =   5530
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_VerDetallePagos.frx":0000
      Column(2)       =   "Frm_VerDetallePagos.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_VerDetallePagos.frx":016C
      FormatStyle(2)  =   "Frm_VerDetallePagos.frx":02A4
      FormatStyle(3)  =   "Frm_VerDetallePagos.frx":0354
      FormatStyle(4)  =   "Frm_VerDetallePagos.frx":0408
      FormatStyle(5)  =   "Frm_VerDetallePagos.frx":04E0
      FormatStyle(6)  =   "Frm_VerDetallePagos.frx":0598
      ImageCount      =   0
      PrinterProperties=   "Frm_VerDetallePagos.frx":0678
   End
End
Attribute VB_Name = "Frm_VerDetallePagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sPeriodo As String
Public sFabrica As String
Public sTipo As String
Public sCodigo As String

Sub Buscar()
Dim strSQL As String
On Error GoTo dprDepurar

strSQL = "EXEC rh_muestra_trabajador_Vacaciones_pagos '" & sFabrica & "','" & sTipo & "','" & sCodigo & "','" & sPeriodo & "'"

Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.ColumnHeaderHeight = 200


GridEX1.ContinuousScroll = True
Exit Sub
Resume
dprDepurar:

errores Err.Number
End Sub
