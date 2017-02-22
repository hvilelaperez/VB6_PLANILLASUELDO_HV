VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_SimulaMens 
   Caption         =   "Rol Mensual de Vacaciones Simuladas"
   ClientHeight    =   2385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   ScaleHeight     =   2385
   ScaleWidth      =   5685
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   5655
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   0
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1780
         TabIndex        =   1
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox txtmes 
         Height          =   300
         Left            =   4800
         TabIndex        =   4
         Top             =   960
         Width           =   630
      End
      Begin VB.ComboBox cmb_Estableci 
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   960
         Width           =   2175
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Width           =   570
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   4200
         TabIndex        =   7
         Top             =   960
         Width           =   390
      End
      Begin VB.Label Label1 
         Caption         =   "Establecimiento:"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   960
         Width           =   1215
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1605
      TabIndex        =   5
      Top             =   1800
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_SimulaMens.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_SimulaMens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String

Private Sub BUSCAFABRICA(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If

        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub CARGA_COMBOS()
    Dim strSQL As String
    strSQL = "SELECT cod_establecimiento + ' - ' + des_establecimiento FROM rh_establecimientos WHERE cod_fabrica = '" & Trim(Me.Txtcod_Fabrica.Text) & "'"
    Call LlenaCombo(Me.cmb_Estableci, strSQL, cCONNECT)
End Sub

Private Sub cmb_Estableci_GotFocus()
Call CARGA_COMBOS
End Sub

Private Sub cmb_Estableci_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Me.txtmes.SetFocus
End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        If MsgBox("Incluye días Trabajados", vbQuestion + vbYesNo, sTit) = vbNo Then
            Call Imp_Reporte
        Else
            Call Imp_Reporte2
        End If
    Case "CANCELAR"
        Unload Me
End Select
End Sub

Sub Imp_Reporte2()
Dim strSQL As String
Dim Adors As New ADODB.Recordset
Dim sEmpresa As String
Dim uu As Object
On Error GoTo Fall
    strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sEmpresa = DevuelveCampo(strSQL, cCONNECT)
    strSQL = "exec rh_muestra_periodo_vacacional_simulado_mensual '" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Trim(Me.txtmes.Text) & "','" & Mid(Me.cmb_Estableci.Text, 1, 2) & "','S'"
 '   Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set uu = CreateObject("Excel.Application")
    uu.workbooks.Open vRuta & "\Rpt_SimulaPlanMes2.XLT"
    uu.Visible = True
    uu.displayalerts = False
    uu.Run "REPORTE", cCONNECT, strSQL, Trim(Me.TxtNom_Fabrica.Text), sEmpresa
    
Exit Sub
Fall:
    MsgBox Err.Description
End Sub

Sub Imp_Reporte()
Dim strSQL As String
Dim Adors As New ADODB.Recordset
Dim sEmpresa As String
Dim uu As Object
On Error GoTo Fall
    strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sEmpresa = DevuelveCampo(strSQL, cCONNECT)
    strSQL = "exec rh_muestra_periodo_vacacional_simulado_mensual '" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Trim(Me.txtmes.Text) & "','" & Mid(Me.cmb_Estableci.Text, 1, 2) & "','N'"
    Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set uu = CreateObject("Excel.Application")
    uu.workbooks.Open vRuta & "\Rpt_SimulaPlanMes.XLT"
    uu.Visible = True
    uu.displayalerts = False
    uu.Run "Reporte", sEmpresa, Adors, Trim(Me.TxtNom_Fabrica.Text), ""
Exit Sub
Fall:
    MsgBox Err.Description
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BUSCAFABRICA 1
    If Txtcod_Fabrica <> "" Then
        Me.cmb_Estableci.SetFocus
    End If
End If
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtmes.Text = LPad(txtmes, 2, "0")
    Me.FunctButt1.SetFocus
End If
End Sub


