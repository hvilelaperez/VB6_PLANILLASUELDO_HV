VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_RptPrestamos 
   Caption         =   "Ultimos prestamos descontados en planilla"
   ClientHeight    =   2685
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8685
   LinkTopic       =   "Form1"
   ScaleHeight     =   2685
   ScaleWidth      =   8685
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2685
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   8535
      Begin VB.TextBox txtDesMotivoPrestamo 
         Height          =   285
         Left            =   2310
         TabIndex        =   24
         Top             =   1740
         Width           =   3705
      End
      Begin VB.TextBox txtCodMotivoPrestamo 
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   23
         Top             =   1740
         Width           =   735
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   0
         Top             =   200
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2280
         TabIndex        =   1
         Top             =   200
         Width           =   3705
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2280
         TabIndex        =   3
         Top             =   500
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Top             =   500
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   3105
         TabIndex        =   5
         Top             =   2130
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_RptPrestamos.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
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
         Height          =   948
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   8175
         Begin VB.OptionButton optMensual 
            Caption         =   "Mensual"
            Height          =   252
            Left            =   1440
            TabIndex        =   13
            Top             =   120
            Width           =   1092
         End
         Begin VB.OptionButton optSemanal 
            Caption         =   "Semanal"
            Height          =   252
            Left            =   120
            TabIndex        =   12
            Top             =   120
            Width           =   1332
         End
         Begin VB.Frame fraMensual 
            Height          =   492
            Left            =   90
            TabIndex        =   20
            Top             =   360
            Width           =   7815
            Begin MSComCtl2.DTPicker dtpMensual 
               Height          =   288
               Left            =   1320
               TabIndex        =   21
               Top             =   120
               Width           =   1248
               _ExtentX        =   2196
               _ExtentY        =   503
               _Version        =   393216
               CustomFormat    =   "MMM yyyy"
               Format          =   127139843
               CurrentDate     =   38983
            End
            Begin VB.Label Label5 
               Caption         =   "Año-Mes"
               Height          =   252
               Left            =   240
               TabIndex        =   22
               Top             =   156
               Width           =   732
            End
         End
         Begin VB.Frame fraSemanal 
            Height          =   492
            Left            =   100
            TabIndex        =   14
            Top             =   360
            Width           =   7812
            Begin VB.TextBox txtAnhioSem 
               Height          =   285
               Left            =   1340
               TabIndex        =   16
               Top             =   140
               Width           =   690
            End
            Begin VB.TextBox txtSemana 
               Height          =   300
               Left            =   3120
               TabIndex        =   15
               Top             =   140
               Width           =   492
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "Año:"
               Height          =   192
               Left            =   120
               TabIndex        =   19
               Top             =   168
               Width           =   336
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Semana :"
               Height          =   192
               Left            =   2280
               TabIndex        =   18
               Top             =   170
               Width           =   672
            End
            Begin VB.Label lblFecha 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               ForeColor       =   &H80000008&
               Height          =   240
               Left            =   3840
               TabIndex        =   17
               Top             =   180
               Width           =   3228
            End
         End
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   612
         Left            =   120
         TabIndex        =   9
         Top             =   960
         Width           =   7212
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   288
            Left            =   1440
            TabIndex        =   10
            Top             =   204
            Width           =   1248
            _ExtentX        =   2196
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   127926275
            CurrentDate     =   38983
         End
         Begin VB.Label Label2 
            Caption         =   "Año-Mes"
            Height          =   252
            Left            =   120
            TabIndex        =   11
            Top             =   240
            Width           =   732
         End
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Motivo Prestamo"
         Height          =   195
         Left            =   180
         TabIndex        =   25
         Top             =   1770
         Width           =   1185
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   200
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   192
         Left            =   240
         TabIndex        =   6
         Top             =   500
         Width           =   972
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   480
      Top             =   2880
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RptPrestamos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public snumcorre As String
Public strSQL As String
Public Strsql_Agrupado As String
Public sreg As Integer, SMP As Integer
Public sgrati As String

Private Sub dtpMensual_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
If KeyCode = 13 Then
    txtCodMotivoPrestamo.SetFocus
End If
End Sub

Private Sub dtpMensual_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtCodMotivoPrestamo.SetFocus
End If
End Sub

Private Sub Form_Load()
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

'FunctButt2.FunctionsUser = sSeguridad
sgrati = "N"
dtpAnoMes.Value = Date
optSemanal.Value = True
dtpMensual.Value = Date
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me

End Select
End Sub
Private Sub optMensual_Click()
    Me.fraSemanal.Visible = False
    Me.fraMensual.Visible = True
    Me.txtAnhioSem = ""
    Me.txtSemana = ""
End Sub

Private Sub optSemanal_Click()
    Me.fraMensual.Visible = False
    Me.fraSemanal.Visible = True
End Sub



'Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
'  If KeyAscii = 13 Then
'        If Trim(Me.Txt_Tipo.Text) = "" Then
'            Call Me.BUSCA_CCOSTO(1)
'        Else
'            Call Me.BUSCA_CCOSTO(3)
'        End If
'    End If
'End Sub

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
        If Txtcod_Fabrica = "001" And (Txt_Tipo = "O" Or Txt_Tipo = "o") Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
            fraSemana.Visible = True
            Me.optSemanal.Value = True
            Me.optMensual.Visible = False
            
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
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and Cod_Fabrica='001'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me

                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Descripcion.Text) & "% ' and Cod_Fabrica='002' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla Where  Cod_Fabrica='001' ORDER BY Descripción"
                    End If

                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)

                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
    End Select
    Codigo = ""
    Descripcion = ""

Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

'Sub BUSCA_CCOSTO(ByVal Tipo As String)
'Dim oTipo As New frmBusqGeneral
'    Dim RS As New ADODB.Recordset
'    Set oTipo.oParent = Me
'    If Tipo = "1" Then
'        oTipo.sQuery = "Rh_muestra_CentroCosto_Ano_Mes '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "'"
'    Else
'         oTipo.sQuery = "Rh_muestra_CentroCosto_Ano_Mes '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "'"
'    End If
'    oTipo.Cargar_Datos
'    oTipo.Show 1
'    If Codigo <> "" Then
'        Me.Txt_Codigo = Trim(Codigo)
'        Me.Txt_Descripcion = Trim(Descripcion)
'        Codigo = ""
'        Descripcion = ""
'    End If
'    Set oTipo = Nothing
'    Set RS = Nothing
'End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
Dim SMES As String
Dim SANO As String
Dim ssemana As String

If Txt_Tipo = "O" And Txtcod_Fabrica = "001" Then
    If Me.optSemanal Then
        SANO = txtAnhioSem
        SMES = ""
        ssemana = txtSemana
    Else
        SANO = Format(dtpMensual, "yyyy")
        SMES = Format(dtpMensual, "mm")
    End If
Else
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    ssemana = ""
End If

    strSQL = "Rh_Muestra_Totales_Centro_CostoXX '" & _
              Txtcod_Fabrica & "','" & _
              SANO & "','" & _
              SMES & "','" & _
              Txt_Tipo & "','" & _
              Txt_Codigo & "','" & _
              txtCodClasePlanilla & "','" & _
              ssemana & "','" & _
              vusu & "'"

    Strsql_Agrupado = "Rh_Muestra_Totales_Centro_Costo_Agrupado '" & Txtcod_Fabrica & "','" & SANO & "','" & SMES & "','" & Txt_Tipo & "','" & Txt_Codigo & "','" & sgrati & "','" & ssemana & "','" & vusu & "','" & txtCodClasePlanilla.Text & "'"

   ' Strsql = "Rh_Muestra_Totales_Centro_Costo_sufijo '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "','" & Txt_Codigo & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'    GridEX1.FrozenColumns = 6

    GridEX1.Columns("Concepto").Width = 3100
    GridEX1.Columns("Concepto").Caption = "Concepto"
    GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("Cod_CenCost").Width = 0
    GridEX1.Columns("Tip_Concepto").Width = 0

    GridEX1.Columns("Cod_CenCost").Width = 0
    GridEX1.Columns("Totales").Width = 0

    GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter

Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim SMES As String
Dim SANO As String
Dim ssemana As String
Dim SFECHA As String
    
    Set oo = CreateObject("excel.application")

        oo.Workbooks.Open App.Path & "\RptPrestamosDescontados.XLT"
        
If Txt_Tipo = "O" And Txtcod_Fabrica = "001" Then
        SANO = txtAnhioSem
        SMES = ""
        ssemana = txtSemana
        SFECHA = SANO + ssemana

Else
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    ssemana = ""
    SFECHA = SANO + SMES
End If


    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", SFECHA, Txtcod_Fabrica.Text, Txt_Tipo.Text, cCONNECT, TxtNom_Fabrica.Text, txtCodMotivoPrestamo.Text
    
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub



Private Sub Txt_Tipo_LostFocus()

'Txt_Tipo_KeyPress 13

End Sub


Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    txtSemana.SetFocus
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        Txt_Tipo.SetFocus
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
            Txtcod_Fabrica = rstAux!COD_FABRICA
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




'Private Sub txtCodClasePlanilla_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        If Trim(Me.txtCodClasePlanilla.Text) = "" Then
'            Call Me.BuscaClasePlanilla(3)
'        Else
'            Call Me.BuscaClasePlanilla(1)
'        End If
'    End If
'End Sub
'
'Private Sub txtDesClasePlanilla_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'      If Trim(txtDesClasePlanilla.Text) = "" Then
'        Call Me.BuscaClasePlanilla(3)
'      Else
'         Call Me.BuscaClasePlanilla(2)
'      End If
'    End If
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


Sub AGRUPADO()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim RS As New ADODB.Recordset
Dim sEmpresa As String

    sEmpresa = DevuelveCampo("SELECT DES_COMP_EMP FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rpt_Costos_Planilla.XLT"


    Set RS = GetRecordset(cCONNECT, Strsql_Agrupado)

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", RS, cCONNECT, sEmpresa
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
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

'Public Sub BuscaClasePlanilla(opcion As Integer)
'Dim sField As String, iRows As Long
'Dim rstAux As ADODB.Recordset
'
'    strSQL = " SELECT RTRIM(Cod_Clase_Planilla) as 'Codigo' , RTRIM(Descripcion_Clase_Planilla) AS 'Descripción' FROM rh_clases_planilla WHERE  cod_clase_planilla not in ('09','10','11','12') and "
'    Me.txtCodClasePlanilla = Trim(txtCodClasePlanilla)
'    Me.txtDesClasePlanilla = Trim(txtDesClasePlanilla)
'    sField = txtCod_Modulo
'    Select Case opcion
'    Case 1: strSQL = strSQL & " Cod_Clase_Planilla   like '%" & Trim(txtCodClasePlanilla.Text) & "%'  "
'    Case 2: strSQL = strSQL & " Descripcion_Clase_Planilla  like '%" & Trim(txtDesClasePlanilla.Text) & "%' "
'    Case 3: strSQL = " SELECT RTRIM(Cod_Clase_Planilla) as 'Codigo' , RTRIM(Descripcion_Clase_Planilla) AS 'Descripción' FROM rh_clases_planilla   where cod_clase_planilla not in ('09','10','11','12')"
'    End Select
'
'
'    txtCodClasePlanilla = ""
'    txtDesClasePlanilla = ""
'    With frmBusqGeneral
'        Set .oParent = Me
'        .sQuery = strSQL
'        .Cargar_Datos
'
'        Codigo = ""
'        Descripcion = ""
'
'        iRows = .DGridLista.RowCount
'        Set rstAux = .DGridLista.ADORecordset
'        If .DGridLista.RowCount > 1 Then
'            .Show vbModal
'        ElseIf .DGridLista.RowCount = 1 Then
'            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
'            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
'        End If
'
'        If Codigo <> "" Then
'            txtCodClasePlanilla = RTrim(Codigo)
'            txtDesClasePlanilla = RTrim(Descripcion)
'            FunctButt1.SetFocus
'        End If
'
'    End With
'    Unload frmBusqGeneral
'    Set frmBusqGeneral = Nothing
'    rstAux.Close
'    Set rstAux = Nothing
'End Sub
'
'


Private Sub txtCodMotivoPrestamo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaMotivoPrestamo 1
    If txtCodMotivoPrestamo <> "" Then
        FunctButt1.SetFocus
    End If

End If
End Sub

Private Sub txtDesMotivoPrestamo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaMotivoPrestamo 2
    If txtDesMotivoPrestamo <> "" Then
        FunctButt1.SetFocus
    End If

End If
End Sub


Private Sub BuscaMotivoPrestamo(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset

    strSQL = "Select Cod_Motivo, Descripcion From Rh_Motivo_Prestamo WHERE "
    txtCodMotivoPrestamo = Trim(txtCodMotivoPrestamo)
    txtDesMotivoPrestamo = Trim(txtDesMotivoPrestamo)
    sField = Txtcod_Fabrica
    Select Case opcion
    Case 1: strSQL = strSQL & "Cod_Motivo like '%" & txtCodMotivoPrestamo & "%'"
    Case 2: strSQL = strSQL & "Descripcion like '%" & txtDesMotivoPrestamo & "%'"
    End Select

    txtCodMotivoPrestamo = ""
    txtDesMotivoPrestamo = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos

        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal

        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodMotivoPrestamo = rstAux!Cod_Motivo
            txtDesMotivoPrestamo = rstAux!Descripcion
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                txtCodMotivoPrestamo.Enabled = False
                txtDesMotivoPrestamo.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


