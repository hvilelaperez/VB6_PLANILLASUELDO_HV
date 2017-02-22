VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Planilla_Ingresos_Por_Rango 
   Caption         =   "Reporte de Ratios de Ingresos "
   ClientHeight    =   3060
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8175
   LinkTopic       =   "Form1"
   ScaleHeight     =   3060
   ScaleWidth      =   8175
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos De Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   2415
      Left            =   30
      TabIndex        =   11
      Top             =   30
      Width           =   8115
      Begin VB.CheckBox chkGrafico 
         Caption         =   "Gráfico"
         Height          =   285
         Left            =   6930
         TabIndex        =   33
         Top             =   2010
         Width           =   1035
      End
      Begin VB.TextBox txtCod_Area 
         Height          =   285
         Left            =   1140
         TabIndex        =   2
         Top             =   1050
         Width           =   750
      End
      Begin VB.TextBox txtNombre_Area 
         Height          =   285
         Left            =   1905
         TabIndex        =   31
         Top             =   1050
         Width           =   2295
      End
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
         Height          =   945
         Left            =   180
         TabIndex        =   21
         Top             =   1380
         Visible         =   0   'False
         Width           =   6405
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   525
            TabIndex        =   3
            Top             =   240
            Width           =   690
         End
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2160
            TabIndex        =   4
            Top             =   240
            Width           =   750
         End
         Begin VB.TextBox txtSemanaFin 
            Height          =   300
            Left            =   2160
            TabIndex        =   6
            Top             =   540
            Width           =   750
         End
         Begin VB.TextBox txtAnioFin 
            Height          =   285
            Left            =   525
            TabIndex        =   5
            Top             =   540
            Width           =   690
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   45
            TabIndex        =   27
            Top             =   285
            Width           =   330
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1365
            TabIndex        =   26
            Top             =   285
            Width           =   675
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3000
            TabIndex        =   25
            Top             =   240
            Width           =   3225
         End
         Begin VB.Label lblFechaFin 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3000
            TabIndex        =   24
            Top             =   540
            Width           =   3225
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1380
            TabIndex        =   23
            Top             =   585
            Width           =   675
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   45
            TabIndex        =   22
            Top             =   585
            Width           =   330
         End
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   945
         Left            =   180
         TabIndex        =   18
         Top             =   1350
         Visible         =   0   'False
         Width           =   2895
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   1380
            TabIndex        =   7
            Top             =   195
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   110493699
            CurrentDate     =   37887
         End
         Begin MSComCtl2.DTPicker dtpAnoMesFin 
            Height          =   285
            Left            =   1380
            TabIndex        =   8
            Top             =   540
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   110493699
            CurrentDate     =   37887
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes-Inicio"
            Height          =   195
            Left            =   180
            TabIndex        =   20
            Top             =   240
            Width           =   1050
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes-Fin"
            Height          =   195
            Left            =   180
            TabIndex        =   19
            Top             =   585
            Width           =   885
         End
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1890
         TabIndex        =   17
         Top             =   690
         Width           =   2295
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1140
         ScrollBars      =   1  'Horizontal
         TabIndex        =   1
         Top             =   690
         Width           =   735
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1140
         MaxLength       =   3
         TabIndex        =   0
         Top             =   300
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1890
         TabIndex        =   16
         Top             =   300
         Width           =   2295
      End
      Begin VB.TextBox Txt_CorrePlanilla 
         Height          =   285
         Left            =   5460
         TabIndex        =   9
         Top             =   300
         Width           =   2535
      End
      Begin VB.Frame Frame2 
         Caption         =   "Estado"
         Height          =   555
         Left            =   4380
         TabIndex        =   12
         Top             =   600
         Width           =   3615
         Begin VB.OptionButton optActivo 
            Caption         =   "Activos"
            Height          =   195
            Left            =   1320
            TabIndex        =   15
            Top             =   270
            Width           =   825
         End
         Begin VB.OptionButton optCesado 
            Caption         =   "Cesados"
            Height          =   195
            Left            =   2490
            TabIndex        =   14
            Top             =   270
            Width           =   945
         End
         Begin VB.OptionButton optTodos 
            Caption         =   "Todos"
            Height          =   195
            Left            =   150
            TabIndex        =   13
            Top             =   270
            Value           =   -1  'True
            Width           =   825
         End
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Area:"
         Height          =   195
         Left            =   210
         TabIndex        =   32
         Top             =   1080
         Width           =   375
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla:"
         Height          =   195
         Left            =   180
         TabIndex        =   30
         Top             =   735
         Width           =   900
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   180
         TabIndex        =   29
         Top             =   345
         Width           =   570
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla:"
         Height          =   195
         Left            =   4380
         TabIndex        =   28
         Top             =   345
         Width           =   975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5280
      TabIndex        =   10
      Top             =   2490
      Width           =   2850
      _ExtentX        =   5027
      _ExtentY        =   900
      Custom          =   $"Frm_Planilla_Ingresos_Por_Rango.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   2460
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Planilla_Ingresos_Por_Rango"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public sql As String
Public Codigo As String
Public Descripcion As String
Private TipoSemana As String

Private Sub Form_Load()
    dtpAnoMes.Value = DateAdd("m", -1, Date)
    dtpAnoMesFin.Value = Date
End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Txt_CorrePlanilla.SetFocus
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte_Planilla
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Txt_CorrePlanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCAPLANILLA
    End If
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If

End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
            If Fra_Anomes.Visible = True Then dtpAnoMes.SetFocus
            If Fra_Anomes.Visible = False Then txtAnhioSem.SetFocus
        End If
        
        If Txtcod_Fabrica = "001" And UCase(Txt_Tipo) = "O" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
        End If
'        SendKeys "{TAB}"
        txtCod_Area.SetFocus
    End If
End Sub


Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% And cod_Fabrica ='" & Txtcod_Fabrica & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    If Txtcod_Fabrica = "001" Then
                        If fraSemana.Visible = True Then txtAnhioSem.SetFocus
                    Else
                        If Fra_Anomes.Visible = True Then dtpAnoMes.SetFocus
                    End If

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAnhioSem.Text) <> "" Then Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub txtCod_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Area.Text) = "" Then
            Call Me.Busca_Area(3)
        Else
            txtCod_Area.Text = Format(txtCod_Area, "000000")
            Call Me.Busca_Area(1)
        End If
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        Txt_Tipo.SetFocus
        If Txtcod_Fabrica = "001" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
        End If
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

Private Sub txtNombre_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.Busca_Area(2)
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TipoSemana = "Inicio"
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
                    If TipoSemana = "Inicio" Then
                        strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                        Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Else
                        strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnioFin.Text & "' AND SEMANA = '" & Me.txtSemanaFin.Text & "' order by Fec_Inicio"
                        Me.lblFechaFin.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
                    End If
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        If TipoSemana = "Inicio" Then
                            oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                        Else
                            oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnioFin.Text & "' order by Fec_Inicio"
                        End If
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        If TipoSemana = "Inicio" Then
                            Me.txtSemana.Text = Trim(Codigo)
                            Me.lblFecha.Caption = Trim(Descripcion)
                        Else
                            Me.txtSemanaFin.Text = Trim(Codigo)
                            Me.lblFechaFin.Caption = Trim(Descripcion)
                        End If
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
   AVANZA 13
End Sub


Public Sub BUSCAPLANILLA()
Dim SANO As String
Dim SMES As String

If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
    SANO = txtAnhioSem
    SMES = txtSemana
Else
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    
End If

On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
       oTipo.sQuery = "select distinct b.Cod_Clase_Planilla,b.Descripcion_Clase_Planilla As Clase " & _
                      "from rh_planilla_Mensual_Cabecera A inner join rh_clases_planilla b " & _
                      "on A.Cod_Clase_Planilla=B.Cod_Clase_Planilla " & _
                      "where COD_FABRICA='" & Txtcod_Fabrica.Text & "' and TIP_PLANILLA='" & Txt_Tipo & "' " & _
                      "order by b.Cod_Clase_Planilla"
       oTipo.Cargar_Datos
       oTipo.Show 1
       If Codigo <> "" Then
          Me.Txt_CorrePlanilla.Tag = Trim(Codigo)
          Me.Txt_CorrePlanilla = Trim(Descripcion)
       End If
         Set oTipo = Nothing
         Set Rs = Nothing
    Codigo = ""
    Descripcion = ""
    FunctButt1.SetFocus
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub txtSemanaFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TipoSemana = "Fin"
        If Trim(Me.txtSemanaFin.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
    Else
        Call SoloNumeros(Me.txtSemanaFin, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub txtAnioFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAnioFin.Text) <> "" Then Me.txtSemanaFin.SetFocus
    Else
        Call SoloNumeros(Me.txtAnioFin, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub Reporte_Planilla()
    Dim oo As Object
    Dim strSQL As String
    Dim strSQL1 As String
    Dim SMES As String
    Dim SFECHA As String
    Dim TipoPanilla As String
    Dim SemanaIni As String
    Dim SemanaFin As String
    Dim AnioIni, AnioFin As String
    Dim MesIni, MesFin As String
    Dim Estado As String
    Dim oRsD As New Recordset
    Dim oRsR As New Recordset
    
    On Error GoTo ErrorImpresion

    If Trim(Txtcod_Fabrica) = "" Then
        MsgBox "Debe seleccionar Fábrica"
        Txtcod_Fabrica.SetFocus
        Exit Sub
    End If
    
    If Trim(Txt_Tipo) = "" Then
        MsgBox "Debe seleccionar Tipo Planilla"
        Txt_Tipo.SetFocus
        Exit Sub
    End If
           
    If UCase(Txt_Tipo) = "O" Then
        If Trim(txtAnhioSem) = "" Then
            MsgBox "Debe Ingresar Año de Inicio"
            txtAnhioSem.SetFocus
            Exit Sub
        End If
        If Trim(txtSemana) = "" Then
            MsgBox "Debe Ingresar Semana de Inicio"
            txtSemana.SetFocus
            Exit Sub
        End If
        If Trim(txtAnioFin) = "" Then
            MsgBox "Debe Ingresar Año Final"
            txtAnioFin.SetFocus
            Exit Sub
        End If
        If Trim(txtSemanaFin) = "" Then
            MsgBox "Debe Ingresar Semana Final"
            txtSemanaFin.SetFocus
            Exit Sub
        End If
    End If
    
    If Trim(Txt_CorrePlanilla) = "" Then
        MsgBox "Debe Seleccionar Clase Planilla"
        Txt_CorrePlanilla.SetFocus
        Exit Sub
    End If
    
    TipoPanilla = Txt_CorrePlanilla.Tag
    
    If UCase(Txt_Tipo) = "O" Then
        AnioIni = txtAnhioSem.Text
        AnioFin = txtAnioFin.Text
        MesIni = txtSemana.Text
        MesFin = txtSemanaFin.Text
        
        SemanaIni = txtAnhioSem.Text & txtSemana.Text
        SemanaFin = txtAnioFin.Text & txtSemanaFin.Text
    Else
        AnioIni = Format(dtpAnoMes, "yyyy")
        AnioFin = Format(dtpAnoMesFin, "yyyy")
        MesIni = Format(dtpAnoMes, "mm")
        MesFin = Format(dtpAnoMesFin, "mm")
        
        SemanaIni = Format(dtpAnoMes, "yyyy") & Format(dtpAnoMes, "mm")
        SemanaFin = Format(dtpAnoMesFin, "yyyy") & Format(dtpAnoMesFin, "mm")
    End If
    
    Estado = ""
    If optActivo.Value = True Then
        Estado = "A"
    ElseIf optCesado.Value = True Then
        Estado = "C"
    End If
    
    If UCase(Txt_Tipo) = "O" Then
        strSQL = "RH_PLANILLA_DETALLADA_INGRESOS_SEMANAL '" & Txt_Tipo.Text & "','" & TipoPanilla & "','" & SemanaIni & "','" & SemanaFin & "','" & Estado & "','" & txtCod_Area.Text & "'"
        strSQL1 = "RH_PLANILLA_DETALLADA_INGRESOS_SEMANAL '" & Txt_Tipo.Text & "','" & TipoPanilla & "','" & SemanaIni & "','" & SemanaFin & "','" & Estado & "','" & txtCod_Area.Text & "','R'"
    Else
        strSQL = "RH_PLANILLA_DETALLADA_INGRESOS_MENSUAL '" & Txt_Tipo.Text & "','" & TipoPanilla & "','" & SemanaIni & "','" & SemanaFin & "','" & Estado & "','" & txtCod_Area.Text & "'"
        strSQL1 = "RH_PLANILLA_DETALLADA_INGRESOS_MENSUAL '" & Txt_Tipo.Text & "','" & TipoPanilla & "','" & SemanaIni & "','" & SemanaFin & "','" & Estado & "','" & txtCod_Area.Text & "','R'"
    End If
    
    Set oRsD = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRsD.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Set oRsR = CargarRecordSetDesconectado(strSQL1, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptPlanilla_Ingresos_Rango.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", oRsD, oRsR, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipo) & "-" & Trim(Txt_CorrePlanilla), AnioIni & "-" & MesIni, AnioFin & "-" & MesFin, TipoPanilla, SemanaIni, SemanaFin, Estado, txtCod_Area.Text, txtNombre_Area.Text, chkGrafico.Value
    
    Exit Sub

ErrorImpresion:

    Set oo = Nothing

    MsgBox err.Description, vbCritical, "Impresion"

End Sub

Public Sub Busca_Area(Tipo As Integer)
    Select Case Tipo
    Case 1:
        strSQL = "SELECT RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO WHERE RH_Cod_Area_Grupo = '" & Trim(Me.txtCod_Area.Text) & "' ORDER BY RH_Des_Area_Grupo"
        Me.txtNombre_Area.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        If Tipo = 2 Then
            oTipo.sQuery = "SELECT RH_Cod_Area_Grupo as 'Código', RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO WHERE RH_Des_Area_Grupo LIKE '%" & Trim(Me.txtNombre_Area.Text) & "%' ORDER BY RH_Des_Area_Grupo"
        Else
            oTipo.sQuery = "SELECT RH_Cod_Area_Grupo as 'Código', RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO ORDER BY RH_Des_Area_Grupo"
        End If
        
        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtCod_Area.Text = Trim(Codigo)
            Me.txtNombre_Area.Text = Trim(Descripcion)
            Codigo = "": Descripcion = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
End Sub

