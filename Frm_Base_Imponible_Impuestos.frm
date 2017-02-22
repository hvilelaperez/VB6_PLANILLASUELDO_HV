VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Base_Imponible_Impuestos 
   Caption         =   "Base Imponible Para Impuestos"
   ClientHeight    =   5130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5865
   LinkTopic       =   "Form1"
   ScaleHeight     =   5130
   ScaleWidth      =   5865
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   4416
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5772
      Begin VB.OptionButton optafpnet 
         Caption         =   "AFP NET"
         Height          =   285
         Left            =   3120
         TabIndex        =   23
         Top             =   720
         Width           =   2415
      End
      Begin VB.OptionButton optImpuestosPolizaVidaLey 
         Caption         =   "Base Imponible Para Impuestos Póliza de Vida Ley"
         Height          =   405
         Left            =   3120
         TabIndex        =   22
         Top             =   270
         Width           =   2535
      End
      Begin VB.OptionButton Opt_Fecha_Cese 
         Caption         =   "Fecha Cese"
         Height          =   255
         Left            =   240
         TabIndex        =   18
         Top             =   1200
         Width           =   1815
      End
      Begin VB.OptionButton Opt_FechaIngreso 
         Caption         =   "Fecha Ingreso"
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   960
         Width           =   1815
      End
      Begin VB.OptionButton Opt_Nacimiento 
         Caption         =   "Fecha Nacimiento"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   720
         Width           =   1815
      End
      Begin VB.Frame Frame2 
         Height          =   2652
         Left            =   120
         TabIndex        =   12
         Top             =   1560
         Width           =   5532
         Begin VB.Frame fraSemana 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   588
            Left            =   120
            TabIndex        =   20
            Top             =   1920
            Width           =   5292
            Begin VB.TextBox txtSemana 
               Height          =   300
               Left            =   1200
               TabIndex        =   7
               Top             =   225
               Width           =   492
            End
            Begin VB.Label lblFecha 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               ForeColor       =   &H80000008&
               Height          =   240
               Left            =   2280
               TabIndex        =   8
               Top             =   240
               Width           =   2868
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Semana :"
               Height          =   192
               Left            =   240
               TabIndex        =   21
               Top             =   240
               Width           =   672
            End
         End
         Begin VB.TextBox Txt_CorrePlanilla 
            Height          =   285
            Left            =   1320
            TabIndex        =   6
            Top             =   1605
            Width           =   2055
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   1320
            MaxLength       =   3
            TabIndex        =   1
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   2040
            TabIndex        =   2
            Top             =   240
            Width           =   3345
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   1320
            TabIndex        =   3
            Top             =   720
            Width           =   735
         End
         Begin VB.TextBox Txt_Planilla 
            Height          =   285
            Left            =   2040
            TabIndex        =   4
            Top             =   720
            Width           =   1575
         End
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   288
            Left            =   1320
            TabIndex        =   5
            Top             =   1200
            Width           =   1248
            _ExtentX        =   2196
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   60882947
            CurrentDate     =   37887
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Clase Planilla"
            Height          =   192
            Left            =   120
            TabIndex        =   19
            Top             =   1620
            Width           =   1056
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   120
            TabIndex        =   15
            Top             =   240
            Width           =   570
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   720
            Width           =   855
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes"
            Height          =   195
            Left            =   120
            TabIndex        =   13
            Top             =   1200
            Width           =   630
         End
      End
      Begin VB.OptionButton Opt_Inei 
         Caption         =   "Encuesta Ministerio de Trabajo "
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   480
         Width           =   2550
      End
      Begin VB.OptionButton Opt_Impuestos 
         Caption         =   "Base Imponible Para Impuestos"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   240
         Value           =   -1  'True
         Width           =   2535
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   516
      Left            =   1440
      TabIndex        =   9
      Top             =   4560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Base_Imponible_Impuestos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   960
      Top             =   6960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Base_Imponible_Impuestos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public strSQL As String

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    KeyAscii = 0
    FunctButt1.SetFocus
    
End If
End Sub

Private Sub Form_Load()
dtpAnoMes.Value = Date
fraSemana.Visible = True
bPolizaVidaLey = False
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
If optafpnet.Value = True Then
    ReporteAFP
Else
    Reporte
End If
Case "SALIR"
    Unload Me
End Select
End Sub

Sub ReporteAFP()
    Dim oRs As New Recordset
    Dim sPeriodo As String
    Dim sTitulo1 As String, sTitulo2 As String, sTitulo3 As String
    
    On Error GoTo SALTO_ERROR
    
        sTitulo3 = "Semana :" & txtSemana.Text & " " & lblFecha
  
        sTitulo1 = "Periodo: " & Format(dtpAnoMes, "yyyy") & "/" & Format(dtpAnoMes, "mm")
 
    
    sTitulo2 = "Tipo: " & Txt_Planilla.Text & "  -  Clase de Planilla: " & Txt_CorrePlanilla.Text
    
    strSQL = "RH_CALCULA_BASE_IMPONIBLE_IMPUESTOS '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Left(Txt_CorrePlanilla.Text, 2) & "','" & Me.txtSemana & "','S','N','S'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptAFPnet.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo1, sTitulo2, Trim(TxtNom_Fabrica.Text), sTitulo3
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
    

End Sub




Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim strSQL_D As String
Dim oRs As New Recordset

    If Opt_Impuestos Then
        strSQL = "RH_CALCULA_BASE_IMPONIBLE_IMPUESTOS '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Left(Txt_CorrePlanilla.Text, 2) & "','" & Me.txtSemana & "'"
        strSQL_D = "rh_muestra_aportaciones_afp_mensual_hialpesa '" & Txtcod_Fabrica & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "','" & Left(Txt_CorrePlanilla.Text, 2) & "'"
        
    End If
    If optImpuestosPolizaVidaLey Then
        strSQL = "RH_CALCULA_BASE_IMPONIBLE_IMPUESTOS '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Left(Txt_CorrePlanilla.Text, 2) & "','" & Me.txtSemana & "','N','S'"
        strSQL_D = "rh_muestra_aportaciones_afp_mensual_hialpesa '" & Txtcod_Fabrica & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "','" & Left(Txt_CorrePlanilla.Text, 2) & "'"
    
    End If
    If Opt_Inei Then
        strSQL = "RH_SM_MUESTRA_CONCEPTOS_REMUNERATIVOS '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "'"
    End If
    If Opt_Nacimiento Then
        strSQL = "RH_SM_MUESTRA_TRABAJADORES_FECHANACIMIENTO '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Format(dtpAnoMes, "mm") & "'"
    End If
    If Opt_FechaIngreso Then
        strSQL = "Rh_Sm_Muestra_Trabajadores_Activos '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "'"
    End If
    
    If Opt_Fecha_Cese Then
        strSQL = "Rh_Sm_Muestra_Trabajadores_Cesados '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "'"
    End If
    



    Set oo = CreateObject("excel.application")
    If Opt_Impuestos Or optImpuestosPolizaVidaLey Then
        oo.Workbooks.Open vRuta & "\RptBase_Imponible_Impuestos.XLT"
    End If
    If Opt_Inei Then
        oo.Workbooks.Open vRuta & "\RptEncuentas.XLT"
    End If
    If Opt_Nacimiento Then
        oo.Workbooks.Open vRuta & "\Rpt_Cumpleaños.XLT"
    End If
    If Opt_Fecha_Cese Or Opt_FechaIngreso Then
        oo.Workbooks.Open vRuta & "\RptBase_Pdt.XLT"
    End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    
    If Opt_Impuestos Or optImpuestosPolizaVidaLey Then
        oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Format(dtpAnoMes, "yyyy") & "/" & Format(dtpAnoMes, "mm"), strSQL_D
    End If
    
    If Opt_Nacimiento Then
        oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica, Format(dtpAnoMes, "mm"), Format(dtpAnoMes, "yyyy")
    End If
    If Opt_Inei Then
        oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Format(dtpAnoMes, "yyyy") & "/" & Format(dtpAnoMes, "mm")
    End If
    If Opt_Fecha_Cese Then
        oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Format(dtpAnoMes, "yyyy") & "/" & Format(dtpAnoMes, "mm"), "TRABAJADORES CESADOS"
    End If
    If Opt_FechaIngreso Then
        oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Format(dtpAnoMes, "yyyy") & "/" & Format(dtpAnoMes, "mm"), "TRABAJADORES INGRESADOS"
    End If
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub Opt_Fecha_Cese_Click()
Txtcod_Fabrica.SetFocus
fraSemana.Visible = False
Me.txtSemana = ""
End Sub

Private Sub Opt_FechaIngreso_Click()
Txtcod_Fabrica.SetFocus
fraSemana.Visible = False
Me.txtSemana = ""
End Sub

Private Sub Opt_Impuestos_Click()
Txtcod_Fabrica.SetFocus
fraSemana.Visible = True
Me.txtSemana = ""
bPolizaVidaLey = False
End Sub

Private Sub Opt_Inei_Click()
Txtcod_Fabrica.SetFocus
fraSemana.Visible = False
Me.txtSemana = ""
End Sub

Private Sub Opt_Nacimiento_Click()
Txtcod_Fabrica.SetFocus
fraSemana.Visible = False
Me.txtSemana = ""
End Sub

Private Sub optImpuestosPolizaVidaLey_Click()
bPolizaVidaLey = True
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      If Trim(Me.Txt_Tipo.Text) = "" Then
          Call Me.BUSCA_TIPTRABAJADOR(3)
      Else
          Call Me.BUSCA_TIPTRABAJADOR(1)
      End If
  End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
End If

End Sub
Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Txt_Tipo.Text) & "' and Cod_Fabrica= '" & Txtcod_Fabrica & "' "
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Txt_Tipo.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%'  and Cod_Fabrica= '" & Txtcod_Fabrica.Text & "'  ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where  Cod_Fabrica= '" & Txtcod_Fabrica.Text & "'  ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Txt_Tipo = Trim(Codigo)
                        Txt_Planilla = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                      dtpAnoMes.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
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
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            Txt_Tipo.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub Txt_CorrePlanilla_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        Call Me.BUSCAPLANILLA
        FunctButt1.SetFocus
    End If
End Sub


Public Sub BUSCAPLANILLA()
Dim SANO As String
Dim SMES As String

If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
    SANO = Format(dtpAnoMes, "yyyy") ' txtAnhioSem
    SMES = Format(dtpAnoMes, "mm") ' txtSemana
Else
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    
End If

On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
       oTipo.sQuery = "RH_Sm_Muestra_PlanillasMES '" & Txtcod_Fabrica.Text & "', '" & Txt_Tipo & "','" & SANO & "','" & SMES & "'"
       oTipo.Cargar_Datos
       oTipo.Show 1
       If Codigo <> "" Then
          Me.Txt_CorrePlanilla.Tag = Trim(Codigo)
          Me.Txt_CorrePlanilla = Trim(Descripcion)
       End If
         Set oTipo = Nothing
         Set rs = Nothing
    Codigo = ""
    Descripcion = ""
    FunctButt1.SetFocus
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

'Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
'  If KeyAscii = 13 Then
'        If Trim(Me.txtAnhioSem.Text) <> "" Then Me.txtSemana.SetFocus
'    Else
'        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
'    End If
'
'End Sub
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
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Format(dtpAnoMes, "yyyy") & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
                    If Me.lblFecha <> "" Then Me.FunctButt1.SetFocus
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Format(dtpAnoMes, "yyyy") & "' order by Fec_Inicio"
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
                    Set rs = Nothing
    End Select
   'AVANZA 13
End Sub
