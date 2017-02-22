VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_PlanillaResumenGerencial 
   Caption         =   "Planilla Resumen Gerencial"
   ClientHeight    =   3465
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8190
   LinkTopic       =   "Form1"
   ScaleHeight     =   3465
   ScaleWidth      =   8190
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
      Height          =   2775
      Left            =   30
      TabIndex        =   8
      Top             =   30
      Width           =   8115
      Begin VB.TextBox Txt_Cargo 
         Height          =   285
         Left            =   2010
         TabIndex        =   24
         Top             =   1410
         Width           =   3375
      End
      Begin VB.TextBox Txt_Codcargo 
         Height          =   285
         Left            =   1140
         TabIndex        =   3
         Top             =   1410
         Width           =   855
      End
      Begin VB.Frame Frame2 
         Caption         =   "Estado"
         Height          =   555
         Left            =   4380
         TabIndex        =   16
         Top             =   600
         Width           =   3615
         Begin VB.OptionButton optTodos 
            Caption         =   "Todos"
            Height          =   195
            Left            =   150
            TabIndex        =   19
            Top             =   270
            Value           =   -1  'True
            Width           =   825
         End
         Begin VB.OptionButton optCesado 
            Caption         =   "Cesados"
            Height          =   195
            Left            =   2490
            TabIndex        =   18
            Top             =   270
            Width           =   945
         End
         Begin VB.OptionButton optActivo 
            Caption         =   "Activos"
            Height          =   195
            Left            =   1320
            TabIndex        =   17
            Top             =   270
            Width           =   825
         End
      End
      Begin VB.TextBox Txt_CorrePlanilla 
         Height          =   285
         Left            =   5460
         TabIndex        =   6
         Top             =   300
         Width           =   2535
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1890
         TabIndex        =   15
         Top             =   300
         Width           =   2295
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1140
         MaxLength       =   3
         TabIndex        =   0
         Top             =   300
         Width           =   735
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1140
         ScrollBars      =   1  'Horizontal
         TabIndex        =   1
         Top             =   690
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1890
         TabIndex        =   14
         Top             =   690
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
         Height          =   825
         Left            =   180
         TabIndex        =   10
         Top             =   1770
         Visible         =   0   'False
         Width           =   6375
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2160
            TabIndex        =   5
            Top             =   330
            Width           =   750
         End
         Begin VB.TextBox txtAnio 
            Height          =   285
            Left            =   525
            TabIndex        =   4
            Top             =   330
            Width           =   690
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   270
            Left            =   3000
            TabIndex        =   13
            Top             =   330
            Width           =   3225
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1365
            TabIndex        =   12
            Top             =   375
            Width           =   675
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   45
            TabIndex        =   11
            Top             =   375
            Width           =   330
         End
      End
      Begin VB.TextBox txtNombre_Area 
         Height          =   285
         Left            =   1905
         TabIndex        =   9
         Top             =   1050
         Width           =   2295
      End
      Begin VB.TextBox txtCod_Area 
         Height          =   285
         Left            =   1140
         TabIndex        =   2
         Top             =   1050
         Width           =   750
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Cargo:"
         Height          =   195
         Left            =   210
         TabIndex        =   25
         Top             =   1425
         Width           =   465
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla:"
         Height          =   195
         Left            =   4380
         TabIndex        =   23
         Top             =   345
         Width           =   975
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   180
         TabIndex        =   22
         Top             =   345
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla:"
         Height          =   195
         Left            =   180
         TabIndex        =   21
         Top             =   735
         Width           =   900
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Area:"
         Height          =   195
         Left            =   210
         TabIndex        =   20
         Top             =   1080
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5280
      TabIndex        =   7
      Top             =   2880
      Width           =   2850
      _ExtentX        =   5027
      _ExtentY        =   900
      Custom          =   $"Frm_PlanillaResumenGerencial.frx":0000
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
      Top             =   2850
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_PlanillaResumenGerencial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public sql As String
Public codigo As String
Public Descripcion As String
Private TipoSemana As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte_Planilla
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Txt_Codcargo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Area.Text) <> "" Then
             Call BuscaCargo(1)
        Else
            MsgBox "Primero debe ingresar el Area", vbCritical, "Atención"
        End If
        If fraSemana.Visible = True Then txtAnio.SetFocus Else Txt_CorrePlanilla.SetFocus
    End If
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
        End If
        
        If Txtcod_Fabrica = "001" And UCase(Txt_Tipo) = "O" Then
            fraSemana.Visible = True
        Else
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
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    If Txtcod_Fabrica = "001" Then
                        If fraSemana.Visible = True Then txtAnio.SetFocus
                    End If

    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub txtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAnio.Text) <> "" Then Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnio, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub txtCod_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Area.Text) = "" Then
'            Call Me.Busca_Area(3)
            Call Busca_CAP_Area(3)
        Else
            txtCod_Area.Text = Format(txtCod_Area, "000000")
            Call Busca_CAP_Area(1)
'            Call Me.Busca_Area(1)
        End If
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtCod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        Txt_Tipo.SetFocus
        If Txtcod_Fabrica = "001" Then
            fraSemana.Visible = True
        Else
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

Private Sub txtNombre_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
'        Call Me.Busca_Area(2)
        Call Busca_CAP_Area(2)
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
                        strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnio.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                        Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
                    End If
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        If TipoSemana = "Inicio" Then
                            oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnio.Text & "' order by Fec_Inicio"
                        End If
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        If TipoSemana = "Inicio" Then
                            Me.txtSemana.Text = Trim(codigo)
                            Me.lblFecha.Caption = Trim(Descripcion)
                        End If
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
   AVANZA 13
End Sub


Public Sub BUSCAPLANILLA()
Dim sAno As String
Dim sMes As String

If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
    sAno = txtAnio
    sMes = txtSemana
Else
    sAno = Format(dtpAnoMes, "yyyy")
    sMes = Format(dtpAnoMes, "mm")
    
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
       If codigo <> "" Then
          Me.Txt_CorrePlanilla.Tag = Trim(codigo)
          Me.Txt_CorrePlanilla = Trim(Descripcion)
       End If
         Set oTipo = Nothing
         Set Rs = Nothing
    codigo = ""
    Descripcion = ""
    FunctButt1.SetFocus
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub Reporte_Planilla()
    Dim oo As Object
    Dim strSQL As String
    Dim strSQL1 As String
    Dim sMes As String
    Dim SFECHA As String
    Dim TipoPanilla As String
    Dim SemanaIni As String
    Dim SemanaFin As String
    Dim AnioIni As String
    Dim MesIni As String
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
        If Trim(txtAnio) = "" Then
            MsgBox "Debe Ingresar Año de Inicio"
            txtAnio.SetFocus
            Exit Sub
        End If
        If Trim(txtSemana) = "" Then
            MsgBox "Debe Ingresar Semana de Inicio"
            txtSemana.SetFocus
            Exit Sub
        End If
    Else
        MsgBox "Tipo de Planilla no permitido"
        Txt_Tipo.SetFocus
        Exit Sub
    End If
    
    If Trim(Txt_CorrePlanilla) = "" Then
        MsgBox "Debe Seleccionar Clase Planilla"
        Txt_CorrePlanilla.SetFocus
        Exit Sub
    End If
    
    TipoPanilla = Txt_CorrePlanilla.Tag
    
    If Txt_Tipo = "O" Then
        AnioIni = txtAnio.Text
        MesIni = txtSemana.Text
        
        SemanaIni = txtAnio.Text & txtSemana.Text
    End If
    
    Estado = ""
    If optActivo.Value = True Then
        Estado = "A"
    ElseIf optCesado.Value = True Then
        Estado = "C"
    End If
    
    If Txt_Tipo = "O" Then
        strSQL = "RH_PLANILLA_RESUMEN_GERENCIAL '" & Txt_Tipo.Text & "','" & TipoPanilla & "','" & SemanaIni & "','" & Estado & "','" & txtCod_Area.Text & "','D','" & Txt_Codcargo.Text & "'"
        strSQL1 = "RH_PLANILLA_RESUMEN_GERENCIAL '" & Txt_Tipo.Text & "','" & TipoPanilla & "','" & SemanaIni & "','" & Estado & "','" & txtCod_Area.Text & "','R','" & Txt_Codcargo.Text & "'"
    End If
    
    Set oRsD = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRsD.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Set oRsR = CargarRecordSetDesconectado(strSQL1, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptPlanilla_Resumen_Gerencial.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", oRsD, oRsR, cCONNECT, txtNombre_Area.Text, AnioIni & "-" & MesIni & " (" & lblFecha.Caption & ")", Txt_Planilla.Text, MesIni, Txt_Cargo.Text
    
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
        If codigo <> "" Then
            Me.txtCod_Area.Text = Trim(codigo)
            Me.txtNombre_Area.Text = Trim(Descripcion)
            codigo = "": Descripcion = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
End Sub

Public Sub Busca_CAP_Area(Tipo As Integer)
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    
    Select Case Tipo
        Case 1:
                oTipo.sQuery = "SELECT RH_COD_AREA as 'Código', RH_DES_AREA as 'Descripción' FROM RH_CAP_AREA WHERE RH_COD_AREA LIKE '%" & Trim(txtCod_Area.Text) & "%' ORDER BY RH_COD_AREA"
        Case 2, 3:
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT RH_COD_AREA as 'Código', RH_DES_AREA as 'Descripción' FROM RH_CAP_AREA WHERE RH_DES_AREA LIKE '%" & Trim(txtNombre_Area.Text) & "%' ORDER BY RH_COD_AREA"
                Else
                    oTipo.sQuery = "SELECT RH_COD_AREA as 'Código', RH_DES_AREA as 'Descripción' FROM RH_CAP_AREA ORDER BY RH_DES_AREA"
                End If
                
    End Select

    Set oTipo.oParent = Me
    oTipo.Cargar_Datos
    oTipo.Show 1
    
    If codigo <> "" Then
        txtCod_Area.Text = Trim(codigo)
        txtNombre_Area.Text = Trim(Descripcion)
        codigo = "": Descripcion = ""
    End If
    
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaCargo(Tipo As String)
    Dim oTipo As New frmBusqGeneral3
    Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION " _
        & " where Flg_Estado='A' and cod_Ocupacion like '%" & Trim(Txt_Codcargo.Text) & "%' and " _
        & " cod_fabrica='" & Txtcod_Fabrica.Text & "' and Cod_Ocupacion In (select RH_Cod_Puesto from RH_CAP_CUADRO_ASIGNACION where RH_Cod_Area='" & Trim(txtCod_Area.Text) & "') " _
        & " order by Codigo"
    Else
        oTipo.sQuery = "select cod_Ocupacion as Codigo, Des_Ocupacion as Descripcion from As_OCUPACION " _
        & " where Flg_Estado='A' and Des_Ocupacion like '%" & Trim(Txt_Cargo.Text) & "%' and " _
        & " cod_fabrica='" & Txtcod_Fabrica.Text & "' and Cod_Ocupacion In (select RH_Cod_Puesto from RH_CAP_CUADRO_ASIGNACION where RH_Cod_Area='" & Trim(txtCod_Area.Text) & "') " _
        & " order by Descripcion"
    End If
    
    
    oTipo.Caption = "Buscar Cargo"
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(codigo) <> "" Then
        Txt_Codcargo.Text = codigo
        Txt_Cargo.Text = Descripcion
        
        codigo = "": Descripcion = ""
        
        Txt_CorrePlanilla.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub



