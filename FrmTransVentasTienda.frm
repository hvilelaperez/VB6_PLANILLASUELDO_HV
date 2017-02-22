VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmTransVentasTienda 
   Caption         =   "TRANSFERENCIA DE VENTAS TIENDA"
   ClientHeight    =   6810
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   ScaleHeight     =   6810
   ScaleWidth      =   8235
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "Detalle"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4335
      Left            =   0
      TabIndex        =   12
      Top             =   1920
      Width           =   8175
      Begin GridEX20.GridEX GridEX1 
         Height          =   4095
         Left            =   120
         TabIndex        =   13
         Top             =   180
         Width           =   7935
         _ExtentX        =   13996
         _ExtentY        =   7223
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
         Column(1)       =   "FrmTransVentasTienda.frx":0000
         Column(2)       =   "FrmTransVentasTienda.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmTransVentasTienda.frx":016C
         FormatStyle(2)  =   "FrmTransVentasTienda.frx":02A4
         FormatStyle(3)  =   "FrmTransVentasTienda.frx":0354
         FormatStyle(4)  =   "FrmTransVentasTienda.frx":0408
         FormatStyle(5)  =   "FrmTransVentasTienda.frx":04E0
         FormatStyle(6)  =   "FrmTransVentasTienda.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmTransVentasTienda.frx":0678
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1875
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   8175
      Begin VB.TextBox txtDesClasePlanilla 
         Height          =   288
         Left            =   2190
         TabIndex        =   18
         Top             =   810
         Width           =   3252
      End
      Begin VB.TextBox txtCodClasePlanilla 
         Height          =   288
         Left            =   1560
         TabIndex        =   17
         Top             =   810
         Width           =   612
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2070
         TabIndex        =   15
         Top             =   510
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1560
         TabIndex        =   14
         Top             =   510
         Width           =   495
      End
      Begin VB.Frame fraSemanal 
         Caption         =   "Semana"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   240
         TabIndex        =   8
         Top             =   1080
         Width           =   7812
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   3120
            TabIndex        =   3
            Top             =   255
            Width           =   492
         End
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   1340
            TabIndex        =   2
            Top             =   255
            Width           =   690
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3840
            TabIndex        =   11
            Top             =   300
            Width           =   3225
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   2280
            TabIndex        =   10
            Top             =   285
            Width           =   675
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   285
            Width           =   330
         End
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
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   6840
         TabIndex        =   4
         Top             =   120
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label6 
         Caption         =   "Clase Planilla : "
         Height          =   255
         Left            =   240
         TabIndex        =   19
         Top             =   855
         Width           =   1095
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   510
         Width           =   855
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
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2250
      TabIndex        =   5
      Top             =   6270
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmTransVentasTienda.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   8760
      Top             =   6360
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmTransVentasTienda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public snumcorre As String
Public strSQL As String
Public Strsql_Agrupado As String
Public sreg As Integer
Public sgrati As String



Private Sub Form_Load()
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

'FunctButt2.FunctionsUser = sSeguridad
sgrati = "N"
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName

    Case "TRANSFERIR"
        If Txtcod_Fabrica.Text = "" Or txtAnhioSem.Text = "" Or txtSemana.Text = "" Then
            MsgBox "Debe ingresar fabrica, año y periodo"
        Else
            Transferir
        End If
        
    Case "IMPRIMIR"
        If Txtcod_Fabrica.Text = "" Or txtAnhioSem.Text = "" Or txtSemana.Text = "" Then
            MsgBox "Debe ingresar fabrica, año y periodo"
        Else
            Reporte
        End If
    Case "SALIR"
        Unload Me

End Select
End Sub

Sub Transferir()
Dim SQL As String, STIT As String
On Error GoTo hand
   STIT = "Transferir Compra Tienda a Planilla"
    
   If MsgBox("Desea Transferir Compra Tienda a Planilla...?", vbQuestion + vbYesNo, STIT) = vbNo Then Exit Sub
 SQL = "RH_TRANSFIERE_COMPRA_TIENDA_A_PLANILLAS '" & Txtcod_Fabrica.Text & "','" & txtAnhioSem.Text & "','" & txtSemana.Text & "','" & vusu & "','" & Format(Date, "dd/mm/yyyy") & "','" & ComputerName & "','" & txtCodClasePlanilla.Text & "','" & Txt_Tipo.Text & "'"
 Call ExecuteSQL(cCONNECT, SQL)
 BUSCAR
    MsgBox "Termino Con Exito El Proceso", vbOK, "Sistema De Planillas"

Exit Sub
hand:
    MsgBox Err.Description, vbCritical, "Mensaje del Sistema"
End Sub





Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    BUSCAR
End Sub


Private Sub BUSCAR()
Dim strSQL As String
On Error GoTo Fin

   
strSQL = "RH_EXTRAE_COMPRA_TIENDA '" & Txtcod_Fabrica.Text & "','" & txtAnhioSem.Text & "','" & txtSemana.Text & "','N','',NULL,'','" & txtCodClasePlanilla.Text & "','','','" & Txt_Tipo.Text & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("cod_Fabrica").Width = 0

      
GridEX1.Columns("Tip_Trabajador").Width = 450
GridEX1.Columns("Tip_Trabajador").Caption = "Tipo"
GridEX1.Columns("Tip_Trabajador").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Cod_trabajador").Width = 630
GridEX1.Columns("Cod_trabajador").Caption = "Codigo"
GridEX1.Columns("Cod_trabajador").HeaderAlignment = jgexAlignCenter
    
GridEX1.Columns("nom_trabajador").Width = 3200
GridEX1.Columns("nom_trabajador").Caption = "Nombre Trab."
GridEX1.Columns("nom_trabajador").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Fec_Cese").Width = 1200
GridEX1.Columns("Fec_Cese").Caption = "Fec. Cese"
GridEX1.Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter
    
GridEX1.Columns("Imp_Total").Width = 2000
GridEX1.Columns("Imp_Total").Caption = "Importe Total"
GridEX1.Columns("Imp_Total").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("Imp_Total").Format = "#,##0.00"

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

    oo.Workbooks.Open App.Path & "\RptTransVentasTienda.XLT"

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", Txtcod_Fabrica.Text, txtAnhioSem.Text, txtSemana.Text, cCONNECT, TxtNom_Fabrica.Text, Txt_Tipo.Text
    
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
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
Dim Rs As New ADODB.Recordset
Dim sEmpresa As String
    sEmpresa = DevuelveCampo("SELECT DES_COMP_EMP FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rpt_Costos_Planilla.XLT"
    Set Rs = GetRecordset(cCONNECT, Strsql_Agrupado)

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", Rs, cCONNECT, sEmpresa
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
                    Me.FunctButt2.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me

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
                          FunctButt2.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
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


Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        If Txt_Tipo <> "" Then txtCodClasePlanilla.SetFocus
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

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    txtCodClasePlanilla.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub txtCodClasePlanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodClasePlanilla.Text) = "" Then
            Call Me.BuscaClasePlanilla(3)
        Else
            Call Me.BuscaClasePlanilla(1)
        End If
    End If
End Sub

Private Sub txtDesClasePlanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDesClasePlanilla.Text) = "" Then
        Call Me.BuscaClasePlanilla(3)
      Else
         Call Me.BuscaClasePlanilla(2)
      End If
    End If
End Sub

Public Sub BuscaClasePlanilla(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_Clase_Planilla) as 'Codigo' , RTRIM(Descripcion_Clase_Planilla) AS 'Descripción' FROM rh_clases_planilla WHERE  cod_clase_planilla not in ('09','10','11','12') and "
    Me.txtCodClasePlanilla = Trim(txtCodClasePlanilla)
    Me.txtDesClasePlanilla = Trim(txtDesClasePlanilla)
    sField = txtCod_Modulo
    Select Case opcion
    Case 1: strSQL = strSQL & " Cod_Clase_Planilla   like '%" & Trim(txtCodClasePlanilla.Text) & "%'  "
    Case 2: strSQL = strSQL & " Descripcion_Clase_Planilla  like '%" & Trim(txtDesClasePlanilla.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Clase_Planilla) as 'Codigo' , RTRIM(Descripcion_Clase_Planilla) AS 'Descripción' FROM rh_clases_planilla   where cod_clase_planilla not in ('09','10','11','12')"
    End Select
    
    
    txtCodClasePlanilla = ""
    txtDesClasePlanilla = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            txtCodClasePlanilla = RTrim(Codigo)
            txtDesClasePlanilla = RTrim(Descripcion)
            txtAnhioSem.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


