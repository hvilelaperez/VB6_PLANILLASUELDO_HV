VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Resumen_Ingresos_Por_Rango 
   Caption         =   "Resumen de Ingresos por Area y Línea"
   ClientHeight    =   3570
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9525
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3570
   ScaleWidth      =   9525
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos de Búsqueda"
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
      Height          =   2805
      Left            =   30
      TabIndex        =   6
      Top             =   30
      Width           =   9465
      Begin VB.TextBox TxtDes_Planta 
         Height          =   285
         Left            =   1680
         TabIndex        =   19
         Top             =   2250
         Width           =   2610
      End
      Begin VB.TextBox TxtCod_Planta 
         Height          =   285
         Left            =   1260
         TabIndex        =   5
         Top             =   2250
         Width           =   375
      End
      Begin VB.TextBox Txt_CorrePlanilla 
         Height          =   285
         Left            =   1260
         TabIndex        =   2
         Top             =   1860
         Width           =   3045
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2010
         TabIndex        =   12
         Top             =   300
         Width           =   2295
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1260
         MaxLength       =   3
         TabIndex        =   0
         Top             =   300
         Width           =   735
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1260
         ScrollBars      =   1  'Horizontal
         TabIndex        =   1
         Text            =   "O"
         Top             =   690
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2010
         TabIndex        =   11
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
         Height          =   765
         Left            =   180
         TabIndex        =   7
         Top             =   990
         Width           =   5085
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   1050
            TabIndex        =   4
            Top             =   360
            Width           =   750
         End
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   135
            TabIndex        =   3
            Top             =   360
            Width           =   690
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   1890
            TabIndex        =   10
            Top             =   360
            Width           =   3045
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1065
            TabIndex        =   9
            Top             =   135
            Width           =   675
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   165
            TabIndex        =   8
            Top             =   165
            Width           =   330
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   2205
         Left            =   5490
         TabIndex        =   20
         Top             =   480
         Width           =   3825
         _ExtentX        =   6747
         _ExtentY        =   3889
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         BackColorBkg    =   -2147483624
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "Frm_Resumen_Ingresos_Por_Rango.frx":0000
         FormatStyle(2)  =   "Frm_Resumen_Ingresos_Por_Rango.frx":0138
         FormatStyle(3)  =   "Frm_Resumen_Ingresos_Por_Rango.frx":01E8
         FormatStyle(4)  =   "Frm_Resumen_Ingresos_Por_Rango.frx":029C
         FormatStyle(5)  =   "Frm_Resumen_Ingresos_Por_Rango.frx":0374
         FormatStyle(6)  =   "Frm_Resumen_Ingresos_Por_Rango.frx":042C
         FormatStyle(7)  =   "Frm_Resumen_Ingresos_Por_Rango.frx":050C
         ImageCount      =   0
         PrinterProperties=   "Frm_Resumen_Ingresos_Por_Rango.frx":052C
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Planta:"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   2280
         Width           =   495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla:"
         Height          =   195
         Left            =   180
         TabIndex        =   16
         Top             =   1905
         Width           =   975
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   180
         TabIndex        =   15
         Top             =   345
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla:"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   735
         Width           =   900
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Area:"
         Height          =   195
         Left            =   5490
         TabIndex        =   13
         Top             =   210
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   6510
      TabIndex        =   17
      Top             =   2910
      Width           =   2880
      _ExtentX        =   5027
      _ExtentY        =   900
      Custom          =   $"Frm_Resumen_Ingresos_Por_Rango.frx":0704
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1620
      Top             =   2940
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Resumen_Ingresos_Por_Rango"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public SQL As String
Public Codigo As String
Public Descripcion As String
Private TipoSemana As String
Dim sAreas As String

Private Sub Form_Load()
    BuscaFabrica (1)
    BUSCA_TIPTRABAJADOR (1)
    Area_Grilla
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Seleccionados
            Reporte
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Txt_CorrePlanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCAPLANILLA
        TxtCod_Planta.SetFocus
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

        txtAnhioSem.SetFocus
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
                    Dim rs As New ADODB.Recordset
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
                    Set rs = Nothing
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

Private Sub BuscaFabrica(opcion As Integer)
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
            If iRows = 1 And opcion = 1 And _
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

Private Sub TxtCod_Planta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaPlanta (1)
    End If
End Sub

Private Sub TxtDes_Planta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaPlanta (2)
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
        Txt_CorrePlanilla.SetFocus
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
                    Dim rs As New ADODB.Recordset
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
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
End Sub

Public Sub BUSCAPLANILLA()
Dim SANO As String
Dim SMES As String

If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
    SANO = txtAnhioSem
    SMES = txtSemana
End If

On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
       oTipo.sQuery = "RH_Sm_Muestra_Planillas '" & Txtcod_Fabrica.Text & "', '" & Txt_Tipo & "','" & SANO & "','" & SMES & "'"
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
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Public Sub BuscaPlanta(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    oTipo.Caption = "Buscar Planta"
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Planta as Codigo, Des_Planta as Descripcion from rh_Planta where Cod_Planta like '%" & TxtCod_Planta & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Planta as Codigo, Des_Planta as Descripcion from rh_Planta where Des_Planta like '%" & TxtDes_Planta & "%' order by descripcion"
    End If
    
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        TxtCod_Planta.Text = Codigo
        TxtDes_Planta.Text = Descripcion
        
        Codigo = "": Descripcion = ""
    Else
        TxtCod_Planta.Text = ""
        TxtDes_Planta.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Sub Area_Grilla()
On Error GoTo hand
    SSQL = "EXEC RRHH_MUESTRA_AREA"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(SSQL, cCONNECT)
    Configurar_Grilla
    Exit Sub
hand:
ErrorHandler err, "CARGAR GRILLA"
End Sub

Sub Configurar_Grilla()
    With GridEX1
        .Columns("Codigo").Visible = False
        .Columns("Descripcion").Width = 2850
    End With

    With GridEX1.Columns("Sel")
        .TextAlignment = jgexAlignCenter
        .ColumnType = jgexCheckBox
        .EditType = jgexEditCheckBox
        .Width = 500
    End With
End Sub

Sub Seleccionados()
    Dim i As Integer, NroReg As Integer
    NroReg = GridEX1.RowCount
    GridEX1.MoveFirst
    
    sAreas = ""
    For i = 1 To NroReg
        If GridEX1.Value(GridEX1.Columns("SEL").Index) Then
            sAreas = Trim(sAreas) + "," + Trim(GridEX1.Value(GridEX1.Columns("Codigo").Index))
        End If
     
        GridEX1.MoveNext
    Next i
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
    If Txt_Tipo <> "O" Then Exit Sub
    
    Dim oo As Object
    Dim sFabrica As String
    Dim sClasePlanilla As String
    Dim sTipoPlanilla As String
    Dim snumcorre As String
    Dim ssemana As String
    Dim SANO As String
    Dim SMES As String
    Dim strSQLArea As String
    Dim strSQLLinea As String
    Dim strSQLResumen As String
    
    If Len(Txt_CorrePlanilla.Text) = 0 Then
        MsgBox "Seleccione Clase Planilla", vbInformation + vbOKOnly, Me.Caption
        Txt_CorrePlanilla.SetFocus
        Exit Sub
    End If
    
    sFabrica = UCase(Trim(TxtNom_Fabrica)) & " [" & Txtcod_Fabrica & "]"
    sClasePlanilla = UCase(Trim(Txt_CorrePlanilla.Text))
    sTipoPlanilla = UCase(Trim(Txt_Planilla.Text)) & " [" & UCase(Trim(Txt_Tipo.Text)) & "]"
    snumcorre = CStr(Val(Txt_CorrePlanilla.Tag))
    ssemana = txtSemana & " [" & lblFecha.Caption & "]"
    
    SANO = txtAnhioSem
    SMES = txtSemana

    If Txt_Tipo = "O" And Left(Txt_CorrePlanilla, 2) <> "03" Then
        strSQLArea = "EXEC rh_muestra_planilla_resumen_ingresos '" & Txtcod_Fabrica & "','" & Txt_Tipo & "'," & Me.Txt_CorrePlanilla.Tag & ",'" & SANO & "','" & SMES & "','A','" & TxtCod_Planta.Text & "', '" & Trim(sAreas) & "'"
        strSQLLinea = "EXEC rh_muestra_planilla_resumen_ingresos '" & Txtcod_Fabrica & "','" & Txt_Tipo & "'," & Me.Txt_CorrePlanilla.Tag & ",'" & SANO & "','" & SMES & "','L','" & TxtCod_Planta.Text & "','" & Trim(sAreas) & "'"
        strSQLResumen = "EXEC rh_muestra_planilla_resumen_ingresos '" & Txtcod_Fabrica & "','" & Txt_Tipo & "'," & Me.Txt_CorrePlanilla.Tag & ",'" & SANO & "','" & SMES & "','R','" & TxtCod_Planta.Text & "','" & Trim(sAreas) & "'"
    End If
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open App.Path & "\RptResumenIngresosAreaLinea.xlt"
      
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQLArea, strSQLLinea, strSQLResumen, cCONNECT, sFabrica, sClasePlanilla, sTipoPlanilla, txtAnhioSem, ssemana, snumcorre
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


