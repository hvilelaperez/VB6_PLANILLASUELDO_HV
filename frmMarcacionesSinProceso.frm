VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmMarcacionesSinProceso 
   Caption         =   "Marcaciones Por Procesar - VASIST"
   ClientHeight    =   1605
   ClientLeft      =   60
   ClientTop       =   360
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   ScaleHeight     =   1605
   ScaleWidth      =   5685
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1530
      TabIndex        =   6
      Top             =   960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMarcacionesSinProceso.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame fraSemanal 
      Height          =   1485
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   5565
      Begin VB.TextBox txtSemana 
         Height          =   300
         Left            =   1320
         TabIndex        =   2
         Top             =   540
         Width           =   735
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   285
         Left            =   1340
         TabIndex        =   1
         Top             =   140
         Width           =   690
      End
      Begin VB.Label lblFecha 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   240
         Left            =   2190
         TabIndex        =   5
         Top             =   570
         Width           =   3225
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Semana :"
         Height          =   195
         Left            =   150
         TabIndex        =   4
         Top             =   540
         Width           =   675
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   192
         Left            =   120
         TabIndex        =   3
         Top             =   168
         Width           =   336
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   -60
      Top             =   90
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMarcacionesSinProceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, Descripcion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me

End Select

End Sub

Sub Reporte()
Dim oo As Object

On Error GoTo AceptarErr

Screen.MousePointer = 11

Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\rptMarcaPorProcesar.XLT"
oo.Visible = True

Dim adoRs As ADODB.Recordset

Set adoRs = CargarRecordSetDesconectado("rh_muestra_posibles_marcaciones_sin_proceso '" & txtAnhioSem.Text & "','" & txtSemana.Text & "'", cCONNECT)

oo.Run "Reporte", adoRs, txtAnhioSem.Text, txtSemana.Text, lblFecha.Caption

Screen.MousePointer = 0

oo.Visible = True
Set oo = Nothing

Exit Sub
AceptarErr:
    MsgBox Err.Description, vbCritical
    Screen.MousePointer = 0
End Sub


Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    txtSemana.SetFocus
End If
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Me.FunctButt1.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me

                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If

                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtSemana.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        Me.FunctButt1.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
        Case 4

    End Select
   'AVANZA 13
End Sub

