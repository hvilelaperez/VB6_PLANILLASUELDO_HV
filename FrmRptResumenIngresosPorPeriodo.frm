VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRptResumenIngresosPorPeriodo 
   Caption         =   "Resumen de Ingresos Por Periodo"
   ClientHeight    =   1845
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4905
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1845
   ScaleWidth      =   4905
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2280
      TabIndex        =   3
      Top             =   1200
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmRptResumenIngresosPorPeriodo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1065
      Left            =   15
      TabIndex        =   1
      Top             =   30
      Width           =   4740
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   285
         Left            =   2280
         TabIndex        =   0
         Top             =   360
         Width           =   885
         _ExtentX        =   1561
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   121110531
         CurrentDate     =   37887
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Periodo a Consultar :"
         Height          =   195
         Left            =   255
         TabIndex        =   2
         Top             =   390
         Width           =   1470
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   0
      TabIndex        =   4
      Top             =   1200
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   900
      Custom          =   "0~0~BONO~Verdadero~Verdadero~&Registrar Bono Libre Mensual~0~0~1~~0~Falso~Falso~&Registrar Bono Libre Mensual~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1355
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   3120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmRptResumenIngresosPorPeriodo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
dtpPeriodo.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub



Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    strSQL = "EXEC RH_MUESTRA_INGRESOS_POR_PERIODO '" & Format(dtpPeriodo, "yyyy") & "'"

    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\RptResumenIngresosPorPeriodo.xltm"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQL, cCONNECT, Format(dtpPeriodo, "yyyy")
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub





Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
FrmRegistroBonoLibreMensual.mostrar
FrmRegistroBonoLibreMensual.Show 1
End Sub


