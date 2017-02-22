VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmPago_Planillas 
   Caption         =   "Pago de Planillas"
   ClientHeight    =   1635
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3570
   LinkTopic       =   "Form1"
   ScaleHeight     =   1635
   ScaleWidth      =   3570
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   458
      TabIndex        =   2
      Top             =   0
      Width           =   2655
      Begin VB.TextBox txtano 
         Height          =   285
         Left            =   1080
         TabIndex        =   0
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Año : "
         Height          =   255
         Left            =   360
         TabIndex        =   3
         Top             =   360
         Width           =   735
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   555
      TabIndex        =   1
      Top             =   960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmPago_Planillas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmPago_Planillas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String


Private Sub Form_Load()
txtano.Text = Year(Date)

End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
           Unload Me
    End Select
End Sub



 Public Sub Reporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset, Adors2 As New ADODB.Recordset, Adors3 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC GERENCIAL_EVOLUCION_MENSUAL_TIPO_PLANILLA '" & txtano.Text & "'"
Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

strSQL = " EXEC GERENCIAL_EVOLUCION_SEMANAL_PLANILLA_CONFECCIONES '" & txtano.Text & "'"
Set Adors2 = CargarRecordSetDesconectado(strSQL, cCONNECT)

strSQL = " EXEC INKADESIGNS..GERENCIAL_EVOLUCION_SEMANAL_PLANILLA_CONFECCIONES '" & txtano.Text & "'"
Set Adors3 = CargarRecordSetDesconectado(strSQL, cCONNECT)


Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\RptPagoPlanilla.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, Adors2, Adors3, rutaLogo, txtano.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & Err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub
