VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Reporte_Variacion_Empleo_Anual 
   Caption         =   "Reporte Variación de Empleo "
   ClientHeight    =   2025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4935
   LinkTopic       =   "Form1"
   ScaleHeight     =   2025
   ScaleWidth      =   4935
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   1110
      Index           =   0
      Left            =   100
      TabIndex        =   1
      Top             =   0
      Width           =   4755
      Begin MSComCtl2.DTPicker DpPeriodo 
         Height          =   310
         Left            =   1275
         TabIndex        =   6
         Top             =   625
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   109314051
         CurrentDate     =   42772
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1995
         TabIndex        =   3
         Top             =   240
         Width           =   2500
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1275
         MaxLength       =   3
         TabIndex        =   2
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Periodo:"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   660
         Width           =   585
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1245
      TabIndex        =   0
      Top             =   1300
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Reporte_Variacion_Empleo_Anual.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4125
      Top             =   1455
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Reporte_Variacion_Empleo_Anual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public scod_fabrica As String
Public fabrica As String
Public TipoAdd As String
Public saccion As String

Private Sub Form_Load()
    DpPeriodo.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Reporte
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        DpPeriodo.SetFocus
    End If
End If
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sEmpresa As String

    Set oo = CreateObject("excel.application")
    
    sEmpresa = DevuelveCampo("select Des_Fabrica from TG_Empresa", cCONNECT)
    oo.Workbooks.Open App.Path & "\RptVariacionEmpleoMensual.XLTM"

    Screen.MousePointer = vbHourglass
    oo.DisplayAlerts = False
    oo.Run "REPORTE", sEmpresa, Format(DpPeriodo.Value, "yyyy"), "exec RH_VARIACION_EMPLEO_MENSUAL", cCONNECT
    'oo.Run "reporte", cCONNECT, cadena
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbDefault
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
    Screen.MousePointer = vbDefault
End Sub




