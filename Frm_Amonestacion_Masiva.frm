VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_Amonestacion_Masiva 
   Caption         =   "Frm_Amonestacion_Masiva"
   ClientHeight    =   7290
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7950
   LinkTopic       =   "Form1"
   ScaleHeight     =   7290
   ScaleWidth      =   7950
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
      Height          =   6540
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   7845
      Begin VB.CheckBox CheckTodas 
         Caption         =   "TODOS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   210
         Left            =   6870
         TabIndex        =   12
         Top             =   1650
         Width           =   885
      End
      Begin VB.OptionButton optArea 
         Caption         =   "Area"
         Height          =   285
         Left            =   210
         TabIndex        =   11
         Top             =   1110
         Width           =   1095
      End
      Begin VB.OptionButton optTrabajador 
         Caption         =   "Trabajador"
         Height          =   285
         Left            =   210
         TabIndex        =   10
         Top             =   690
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.CommandButton cmdBuscaArea 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   300
         Left            =   2100
         TabIndex        =   9
         Top             =   1050
         Width           =   330
      End
      Begin VB.TextBox txtNombre_Area 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2460
         TabIndex        =   8
         Top             =   1080
         Width           =   2895
      End
      Begin VB.TextBox txtCod_Area 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1395
         TabIndex        =   7
         Top             =   1080
         Width           =   690
      End
      Begin VB.TextBox txtCod_Trabajador 
         Height          =   285
         Left            =   1395
         TabIndex        =   6
         Top             =   660
         Width           =   690
      End
      Begin VB.TextBox txtNombre_Trabajador 
         Height          =   285
         Left            =   2460
         TabIndex        =   5
         Top             =   675
         Width           =   2895
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   1395
         TabIndex        =   4
         Top             =   285
         Width           =   690
      End
      Begin VB.TextBox txtNom_Fabrica 
         Height          =   285
         Left            =   2445
         TabIndex        =   3
         Top             =   285
         Width           =   2910
      End
      Begin VB.CommandButton cmdBuscaTrabajador 
         Caption         =   "..."
         Height          =   300
         Left            =   2100
         TabIndex        =   2
         Top             =   645
         Width           =   330
      End
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         Height          =   300
         Left            =   2100
         TabIndex        =   1
         Top             =   255
         Width           =   330
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4530
         Left            =   120
         TabIndex        =   13
         Top             =   1920
         Width           =   7590
         _ExtentX        =   13388
         _ExtentY        =   7990
         Version         =   "2.0"
         HoldSortSettings=   -1  'True
         DefaultGroupMode=   1
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "Frm_Amonestacion_Masiva.frx":0000
         Column(2)       =   "Frm_Amonestacion_Masiva.frx":00C8
         FormatStylesCount=   8
         FormatStyle(1)  =   "Frm_Amonestacion_Masiva.frx":016C
         FormatStyle(2)  =   "Frm_Amonestacion_Masiva.frx":02A4
         FormatStyle(3)  =   "Frm_Amonestacion_Masiva.frx":0354
         FormatStyle(4)  =   "Frm_Amonestacion_Masiva.frx":0408
         FormatStyle(5)  =   "Frm_Amonestacion_Masiva.frx":04E0
         FormatStyle(6)  =   "Frm_Amonestacion_Masiva.frx":0598
         FormatStyle(7)  =   "Frm_Amonestacion_Masiva.frx":0678
         FormatStyle(8)  =   "Frm_Amonestacion_Masiva.frx":0724
         ImageCount      =   0
         PrinterProperties=   "Frm_Amonestacion_Masiva.frx":07D4
      End
      Begin MSComCtl2.DTPicker dtpFin 
         Height          =   330
         Left            =   4290
         TabIndex        =   14
         Top             =   1500
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   123404289
         CurrentDate     =   37602
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   330
         Left            =   1380
         TabIndex        =   15
         Top             =   1500
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   123404289
         CurrentDate     =   37602
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   345
         Width           =   525
      End
      Begin VB.Label Label1 
         Caption         =   "Fin:"
         Height          =   195
         Left            =   3630
         TabIndex        =   17
         Top             =   1560
         Width           =   435
      End
      Begin VB.Label Label2 
         Caption         =   "Inicio:"
         Height          =   210
         Left            =   240
         TabIndex        =   16
         Top             =   1560
         Width           =   420
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2160
      TabIndex        =   19
      Top             =   6660
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Amonestacion_Masiva.frx":09AC
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   480
      Top             =   6630
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Amonestacion_Masiva"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String, Descripcion As String, varCod_Fabrica As String
Dim strSQL As String, sTit As String, sErr As String, iDia As Integer
Dim Opcion As String
Public Cod_conceptos   As String

Public Sub BUSCA_FABRICA(Tipo As Integer)
    Select Case Tipo
    Case 1:
        strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "' ORDER BY Abr_Fabrica"
        Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        If Tipo = 2 Then
            oTipo.sQuery = "SELECT Cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Cod_Fabrica"
        Else
            oTipo.sQuery = "SELECT Cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY Cod_Fabrica"
        End If
        
        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtAbr_Fabrica.Text = Trim(Codigo)
            Me.txtNom_Fabrica.Text = Trim(Descripcion)
            Codigo = "": Descripcion = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
    optTrabajador.SetFocus
End Sub

Public Sub BUSCA_OPERARIO(Tipo As Integer)
    
    strSQL = "SELECT count(Cod_Fabrica) FROM TG_FABRICA WHERE Cod_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "'"
    If DevuelveCampo(strSQL, cCONNECT) = 0 Then
        Call MsgBox("El código de fabrica seleccionada no es válida. Sirvase verificar", vbInformation, "Mensaje")
        Me.txtAbr_Fabrica.SetFocus
        Exit Sub
    Else
'        strSQL = "SELECT Cod_Fabrica FROM TG_FABRICA WHERE Cod_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "'"
        Me.varCod_Fabrica = Trim(Me.txtAbr_Fabrica.Text) ''DevuelveCampo(strSQL, cConnect)
    End If

    Select Case Tipo
    Case 1:
        strSQL = "SELECT RTRIM(Apellido_Paterno) + ' ' + RTRIM(Apellido_Materno) + ', ' + RTRIM(Nombre_Trabajador) AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Tip_Trabajador + Cod_Trabajador = '" & Trim(Me.txtCod_Trabajador.Text) & "'"
        Me.txtNombre_Trabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        If Tipo = 2 Then
            oTipo.sQuery = "SELECT Tip_Trabajador + Cod_Trabajador AS 'Código',RTRIM(Apellido_Paterno) + ' ' + RTRIM(Apellido_Materno) + ', ' + RTRIM(Nombre_Trabajador) AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Apellido_Paterno LIKE '%" & Trim(Me.txtNombre_Trabajador.Text) & "%'"
        Else
            oTipo.sQuery = "SELECT Tip_Trabajador + Cod_Trabajador AS 'Código',RTRIM(Apellido_Paterno) + ' ' + RTRIM(Apellido_Materno) + ', ' + RTRIM(Nombre_Trabajador) AS 'Descripción' FROM TG_OPERARIO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "'"
        End If
        
        oTipo.Cargar_Datos
        oTipo.gexLista.Columns(1).Width = 700
        oTipo.gexLista.Columns(2).Width = 3500
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtCod_Trabajador.Text = Trim(Codigo)
            Me.txtNombre_Trabajador.Text = Trim(Descripcion)
            Codigo = "": Descripcion = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
End Sub

Private Sub CheckTodas_Click()
    Dim Rs As New ADODB.Recordset
    Dim valor As Boolean
    Dim i As Long
    
    If GridEX1.RowCount < 1 Then Exit Sub
    If CheckTodas.Value = Checked Then
        valor = True
    Else
        valor = False
    End If
    
    GridEX1.Update
    Set Rs = GridEX1.ADORecordset
    Rs.MoveFirst
    Do While Not Rs.EOF
        Rs("Sel") = valor
        Rs.MoveNext
    Loop
    Rs.MoveFirst
    Rs.Update
    Set GridEX1.ADORecordset = Rs
    CONFIGURA_GRILLA
End Sub

Private Sub cmdBuscaArea_Click()
    Call Me.BUSCA_AREA(3)
    Call mostrar
End Sub

Private Sub cmdBuscaFabrica_Click()
    Call Me.BUSCA_FABRICA(3)
End Sub

Private Sub cmdBuscaTrabajador_Click()
    Call Me.BUSCA_OPERARIO(3)
    Call mostrar
End Sub

Private Sub dtpEnt_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub dtpSal_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Form_Load()
    Call BUSCA_CONCEPTO(4)
    dtpFin = Now
    dtpInicio = Now
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ACEPTAR"
        If GridEX1.RowCount > 0 Then
            GuardarAsist
        End If
        
    Case "CANCELAR"
        Unload Me
    End Select
End Sub

Private Sub GuardarAsist()
On Error GoTo ErrGrd
    Dim i As Integer
    Dim sTipTrabajador As String, sCodTrabajador As String
    Dim oRs As New ADODB.Recordset
        
    Cod_conceptos = conceptosSelc
    
    GridEX1.Update
    Set oRs = GridEX1.ADORecordset

    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("Sel").Value) = True Then
            sTipTrabajador = oRs.Fields("Tip_Trabajador").Value
            sCodTrabajador = oRs.Fields("Cod_Trabajador").Value
            
            strSQL = "EXEC AS_COMPENSACION_MASIVA '" & dtpInicio.Value & "','" & dtpFin.Value & "','" & Cod_conceptos & "','" & sTipTrabajador & "','" & Trim(sCodTrabajador) & "','" & txtAbr_Fabrica.Text & "'"
            ExecuteSQL cCONNECT, strSQL
        End If
        oRs.MoveNext
    Loop
    
    Screen.MousePointer = 0
    
    If sCodTrabajador = "" Then
        MsgBox "Debe Seleccionar Trabajador", vbInformation + vbOKOnly, sTit
    Else
        MsgBox "Proceso Terminado", vbInformation + vbOKOnly, "Asistencia"
    End If
    LimpiaDatos
    Exit Sub
ErrGrd:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub LimpiaDatos()
    txtCod_Trabajador = ""
    txtNombre_Trabajador = ""
    txtCod_Area = ""
    txtNombre_Area = ""
End Sub

Private Sub OptArea_Click()
    If optArea.Value = True Then
        txtCod_Trabajador.Enabled = False
        txtNombre_Trabajador.Enabled = False
        cmdBuscaTrabajador.Enabled = False
        txtCod_Area.Enabled = True
        txtNombre_Area.Enabled = True
        cmdBuscaArea.Enabled = True
        txtCod_Trabajador.Text = ""
        txtNombre_Trabajador.Text = ""
        txtCod_Area.SetFocus
        Opcion = "A"
    End If
End Sub

Private Sub opttrabajador_Click()
    If optTrabajador.Value = True Then
        txtCod_Trabajador.Enabled = True
        txtNombre_Trabajador.Enabled = True
        cmdBuscaTrabajador.Enabled = True
        txtCod_Area.Enabled = False
        txtNombre_Area.Enabled = False
        cmdBuscaArea.Enabled = False
        txtCod_Area.Text = ""
        txtNombre_Area.Text = ""
        txtCod_Trabajador.SetFocus
        Opcion = "T"
    End If
End Sub

Private Sub txtAbr_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAbr_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(1)
        End If
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtCod_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Area.Text) = "" Then
            Call Me.BUSCA_AREA(3)
        Else
            Call Me.BUSCA_AREA(1)
        End If
        Call mostrar
'        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Opcion = "T"
        If Trim(txtCod_Trabajador.Text) = "" Then
            Call Me.BUSCA_OPERARIO(3)
        Else
            Call Me.BUSCA_OPERARIO(1)
        End If
        Call mostrar
'        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_FABRICA(2)
        SendKeys "{TAB}"
    End If
    
End Sub

Private Sub txtNombre_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_AREA(2)
        Call mostrar
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtNombre_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_OPERARIO(2)
        Call mostrar
        SendKeys "{TAB}"
    End If
End Sub

Public Sub BUSCA_AREA(Tipo As Integer)
    strSQL = "SELECT count(Cod_Fabrica) FROM TG_FABRICA WHERE Cod_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "'"
    If DevuelveCampo(strSQL, cCONNECT) = 0 Then
        Call MsgBox("El código de fabrica seleccionada no es válida. Sirvase verificar", vbInformation, "Mensaje")
        Me.txtAbr_Fabrica.SetFocus
        Exit Sub
    Else
        Me.varCod_Fabrica = Trim(Me.txtAbr_Fabrica.Text)
    End If
    
    Select Case Tipo
    Case 1:
        strSQL = "SELECT RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO WHERE RH_Cod_Area_Grupo = '" & Trim(Me.txtCod_Area.Text) & "' ORDER BY RH_Des_Area_Grupo"
        Me.txtNombre_Area.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        If Tipo = 2 Then
            oTipo.sQuery = "SELECT RH_Cod_Area_Grupo as 'Código', RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO WHERE RH_Des_Area_Grupo LIKE '%" & Trim(Me.txtNombre_Area.Text) & "%' ORDER BY RH_Cod_Area_Grupo"
        Else
            oTipo.sQuery = "SELECT RH_Cod_Area_Grupo as 'Código', RH_Des_Area_Grupo as 'Descripción' FROM RH_CAP_AREA_GRUPO ORDER BY RH_Cod_Area_Grupo"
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

Sub mostrar()
On Error GoTo Fin
    strSQL = "RH_MUESTRA_TRABAJADORES_AREA_GRUPO_RRHH '" & txtAbr_Fabrica.Text & "','" & txtCod_Trabajador.Text & "','" & txtCod_Area.Text & "','" & Opcion & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.SetFocus
    'GridEX1.FrozenColumns = 6
    CONFIGURA_GRILLA
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub CONFIGURA_GRILLA()
    GridEX1.Columns("Tip_Trabajador").Width = 650
    GridEX1.Columns("Tip_Trabajador").Caption = "Tipo"
    
    GridEX1.Columns("Cod_Trabajador").Width = 1200
    GridEX1.Columns("Cod_Trabajador").Caption = "Código"
    
    GridEX1.Columns("Apellido_Paterno").Width = 1200
    GridEX1.Columns("Apellido_Paterno").Caption = "Apellido Paterno"
    
    GridEX1.Columns("Apellido_Materno").Width = 1500
    GridEX1.Columns("Apellido_Materno").Caption = "Apellido Materno"
    
    GridEX1.Columns("Nombre_Trabajador").Width = 2000
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    
    GridEX1.Columns("Sel").ColumnType = jgexCheckBox
    GridEX1.Columns("Sel").Visible = True
    GridEX1.Columns("Sel").EditType = jgexEditCheckBox
    GridEX1.Columns("Sel").Width = 500
End Sub

Private Function conceptosSelc() As String
 Dim sCodigo  As String
 Dim sDescripcion  As String
 
 Dim oRs As New ADODB.Recordset
    GridEX2.Update
    Set oRs = GridEX2.ADORecordset
    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("SEL").Value) = True Then
                sCodigo = sCodigo + "," + Trim(oRs.Fields("Código").Value)
        End If
        oRs.MoveNext
    Loop
    conceptosSelc = sCodigo
End Function

Public Sub BUSCA_CONCEPTO(Tipo As Integer)
 strSQL = "Rh_muestra_Conceptos '" & Tipo & "',' ', '' "
 Set GridEX2.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
 
 Call ConfiguraGrilla
End Sub

Private Sub ConfiguraGrilla()
    On Error GoTo SALTO_ERROR
    With GridEX2
        .Columns("SEL").Visible = True
        .Columns("Código").Visible = True
        .Columns("Descripción").Visible = True
        
        With .Columns("SEL")
            .Caption = "SEL"
            .Width = 500
        End With
        
        With .Columns("sel")
            .Width = 500
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
        With .Columns("Código")
            .Width = 1500
            .HeaderAlignment = jgexAlignCenter
        End With
        With .Columns("Descripción")
            .Width = 3500
            .HeaderAlignment = jgexAlignCenter
        End With

    End With
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub


