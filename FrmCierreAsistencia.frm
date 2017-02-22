VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmCierreAsistencia 
   Caption         =   "Cierre de Asistencia"
   ClientHeight    =   7095
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7005
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   7005
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2550
      Left            =   60
      TabIndex        =   3
      Top             =   3795
      Width           =   6900
      Begin VB.Frame Frame2 
         Caption         =   "Estado"
         Height          =   555
         Left            =   180
         TabIndex        =   19
         Top             =   1860
         Width           =   2775
         Begin VB.OptionButton optCerrar 
            Caption         =   "Cerrar"
            Height          =   195
            Left            =   660
            TabIndex        =   21
            Top             =   270
            Value           =   -1  'True
            Width           =   825
         End
         Begin VB.OptionButton optAbrir 
            Caption         =   "Abrir"
            Height          =   195
            Left            =   1800
            TabIndex        =   20
            Top             =   270
            Width           =   945
         End
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   645
         Left            =   180
         TabIndex        =   10
         Top             =   1560
         Visible         =   0   'False
         Width           =   2895
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   1170
            TabIndex        =   11
            Top             =   225
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   103677955
            CurrentDate     =   37887
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año - Mes"
            Height          =   195
            Left            =   180
            TabIndex        =   12
            Top             =   270
            Width           =   720
         End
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
         Height          =   645
         Left            =   180
         TabIndex        =   13
         Top             =   1170
         Visible         =   0   'False
         Width           =   6405
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   525
            TabIndex        =   8
            Top             =   240
            Width           =   690
         End
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2160
            TabIndex        =   9
            Top             =   210
            Width           =   750
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   45
            TabIndex        =   16
            Top             =   285
            Width           =   330
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1365
            TabIndex        =   15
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
            TabIndex        =   14
            Top             =   240
            Width           =   3225
         End
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1950
         TabIndex        =   7
         Top             =   810
         Width           =   2295
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1200
         ScrollBars      =   1  'Horizontal
         TabIndex        =   6
         Top             =   810
         Width           =   735
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1200
         MaxLength       =   3
         TabIndex        =   5
         Top             =   420
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1950
         TabIndex        =   4
         Top             =   420
         Width           =   2295
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla:"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   855
         Width           =   900
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   180
         TabIndex        =   17
         Top             =   465
         Width           =   570
      End
   End
   Begin VB.Frame fraCargos 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3705
      Left            =   60
      TabIndex        =   1
      Top             =   30
      Width           =   6885
      Begin GridEX20.GridEX gexAgenteCarga 
         Height          =   3345
         Left            =   0
         TabIndex        =   2
         Top             =   210
         Width           =   6765
         _ExtentX        =   11933
         _ExtentY        =   5900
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
         Column(1)       =   "FrmCierreAsistencia.frx":0000
         Column(2)       =   "FrmCierreAsistencia.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmCierreAsistencia.frx":016C
         FormatStyle(2)  =   "FrmCierreAsistencia.frx":02A4
         FormatStyle(3)  =   "FrmCierreAsistencia.frx":0354
         FormatStyle(4)  =   "FrmCierreAsistencia.frx":0408
         FormatStyle(5)  =   "FrmCierreAsistencia.frx":04E0
         FormatStyle(6)  =   "FrmCierreAsistencia.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmCierreAsistencia.frx":0678
      End
   End
   Begin Mantenimientos.MantFunc MantFunc2 
      Height          =   540
      Left            =   1620
      TabIndex        =   0
      Top             =   6450
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmCierreAsistencia.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmCierreAsistencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim stipo As String
Public strSQL As String
Public sql As String
Public codigo As String
Public Descripcion As String

Private Sub Form_Load()
Call CARGA_GRID
Call INHABILITA_DATOS
Call Txtcod_Fabrica_KeyPress(13)
dtpAnoMes.Value = Date
End Sub

Sub CARGA_GRID()
    
    strSQL = "EXEC RH_Muestra_Cierre_Asistencia"
    
    Set gexAgenteCarga.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    SetGeneralGridEX gexAgenteCarga, 0, 1
    
    If Me.gexAgenteCarga.RowCount > 0 Then
    Call CARGA_DATOS
    End If
    
End Sub

Public Sub LIMPIA_DATOS()
    Me.Txt_Tipo.Text = ""
    Me.Txt_Planilla.Text = ""
    Me.txtAnhioSem.Text = ""
    Me.txtSemana.Text = ""
    Me.lblFecha.Caption = ""
End Sub

Public Sub HABILITA_DATOS()
    Me.Txtcod_Fabrica.Enabled = True
    Me.TxtNom_Fabrica.Enabled = True
    Me.Txt_Tipo.Enabled = True
    Me.Txt_Planilla.Enabled = True
    Me.fraSemana.Enabled = True
    Me.Fra_Anomes.Enabled = True
    Me.optCerrar.Enabled = True
    Me.optAbrir.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Me.Txtcod_Fabrica.Enabled = False
    Me.TxtNom_Fabrica.Enabled = False
    Me.Txt_Tipo.Enabled = False
    Me.Txt_Planilla.Enabled = False
    Me.fraSemana.Enabled = False
    Me.Fra_Anomes.Enabled = False
    Me.optCerrar.Enabled = False
    Me.optAbrir.Enabled = False
End Sub

Public Sub HABILITA_DATOS_MOD()
    Me.optCerrar.Enabled = True
    Me.optAbrir.Enabled = True
End Sub

Sub SALVAR_DATOS()
    Dim strSQL As String
    Dim vEstado As String
    Dim vAnio As String
    Dim vMes As String
    Dim vSemana As String
    
    On Error GoTo Salvar_DatosErr
    
    If optCerrar.Value = True Then
        vEstado = "C"
    Else
        vEstado = "A"
    End If
    
    If Txt_Tipo = "E" Then
        vMes = String(2 - Len(Month(dtpAnoMes.Value)), "0") & Month(dtpAnoMes.Value)
        vAnio = Year(dtpAnoMes.Value)
    Else
        vAnio = Trim(txtAnhioSem.Text)
        vSemana = Trim(txtSemana.Text)
    End If
    
    strSQL = "EXEC RH_Man_Cierre_Asistencia '" & stipo & "','" & Trim(Txtcod_Fabrica.Text) & "','" & vAnio & "','" & vSemana & "','" & vMes & "','" & Trim(Txt_Tipo.Text) & "','" & vEstado & "','" & vusu & "'"
      
    ExecuteCommandSQL cCONNECT, strSQL

    Dim amensaje As New clsMessages
    amensaje.codigo = CodeMsg.kMESSAGE_INF_DATA_SAVE
    Informa "", amensaje
    
    Exit Sub
Salvar_DatosErr:
    ErrorHandler err, "Salvar_Datos"
End Sub

Public Sub CARGA_DATOS()
    If Me.gexAgenteCarga.RowCount > 0 Then
        Me.Txtcod_Fabrica.Text = gexAgenteCarga.Value(gexAgenteCarga.Columns("COD_FABRICA").Index)
        Me.Txt_Tipo.Text = gexAgenteCarga.Value(gexAgenteCarga.Columns("TIPO").Index)
        Call Me.BUSCA_TIPTRABAJADOR(1)
        
        If Txt_Tipo = "O" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
            Me.txtAnhioSem.Text = gexAgenteCarga.Value(gexAgenteCarga.Columns("ANO").Index)
            Me.txtSemana.Text = gexAgenteCarga.Value(gexAgenteCarga.Columns("SEMANA").Index)
            Me.lblFecha.Caption = gexAgenteCarga.Value(gexAgenteCarga.Columns("FEC_INI_CIERRE").Index) & " - " & gexAgenteCarga.Value(gexAgenteCarga.Columns("FEC_FIN_CIERRE").Index)
        
        ElseIf Txt_Tipo = "E" Then
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
            Me.dtpAnoMes.Value = "01/" & gexAgenteCarga.Value(gexAgenteCarga.Columns("MES").Index) & "/" & gexAgenteCarga.Value(gexAgenteCarga.Columns("ANO").Index)
        End If
        
        If gexAgenteCarga.Value(gexAgenteCarga.Columns("ESTADO").Index) = "A" Then
            optAbrir.Value = True
        Else
            optCerrar.Value = True
        End If
    End If
    gexAgenteCarga.Columns("ANO").Width = 600
    gexAgenteCarga.Columns("SEMANA").Width = 600
    gexAgenteCarga.Columns("MES").Width = 600
    gexAgenteCarga.Columns("TIPO").Width = 600
    gexAgenteCarga.Columns("COD_FABRICA").Visible = False
End Sub

Private Sub MantFunc2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Dim Eliminar As Integer
    Dim vRow As Long
    Select Case ActionName
        Case "ADICIONAR"
            stipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Txt_Tipo.SetFocus
            HabilitaMant Me.MantFunc2, "GRABAR/DESHACER"
        Case "MODIFICAR"
            stipo = "U"
            Call HABILITA_DATOS_MOD
            HabilitaMant Me.MantFunc2, "GRABAR/DESHACER"
        Case "ELIMINAR"
            Eliminar = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Combinación-Detalle")
            If Eliminar = vbYes Then
                stipo = "D"
                Call SALVAR_DATOS
                Call CARGA_GRID
                stipo = ""
            End If
        Case "GRABAR"
            Call SALVAR_DATOS
            Call CARGA_GRID
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc2, "ADICIONAR/MODIFICAR/ELIMINAR"
            stipo = ""
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc2, "ADICIONAR/MODIFICAR/ELIMINAR"
            stipo = ""
         Case "SALIR"
            Unload Me
      End Select
End Sub

Private Sub gexAgenteCarga_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call CARGA_DATOS
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAnhioSem.Text) <> "" Then Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If Txtcod_Fabrica <> "" Then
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
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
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

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
            If Fra_Anomes.Visible = True Then dtpAnoMes.SetFocus
            If Fra_Anomes.Visible = False Then txtAnhioSem.SetFocus
        End If
        
        If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
            txtAnhioSem.SetFocus
        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
            dtpAnoMes.SetFocus
        End If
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
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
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
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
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
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtSemana.Text = Trim(codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
   AVANZA 13
End Sub

