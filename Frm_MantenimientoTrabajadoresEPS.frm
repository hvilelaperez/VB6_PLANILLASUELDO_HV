VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_MantenimientoTrabajadoresEPS 
   Caption         =   "Trabajadores con EPS"
   ClientHeight    =   8385
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8595
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8385
   ScaleWidth      =   8595
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   30
      TabIndex        =   0
      Top             =   5190
      Width           =   8535
      Begin VB.TextBox txtAsumeTrabajador 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2130
         MaxLength       =   200
         TabIndex        =   15
         Top             =   1980
         Width           =   1185
      End
      Begin VB.TextBox txtAsumeEmpresa 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2130
         MaxLength       =   200
         TabIndex        =   13
         Top             =   1620
         Width           =   1185
      End
      Begin VB.TextBox txtHijos 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2130
         MaxLength       =   200
         TabIndex        =   11
         Top             =   1260
         Width           =   1185
      End
      Begin VB.TextBox txtTrabajador 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3330
         MaxLength       =   200
         TabIndex        =   10
         Top             =   240
         Width           =   4995
      End
      Begin VB.TextBox txtPlan 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2130
         MaxLength       =   200
         TabIndex        =   2
         Top             =   600
         Width           =   1185
      End
      Begin VB.TextBox txtDerechoHab 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2130
         MaxLength       =   200
         TabIndex        =   1
         Top             =   930
         Width           =   1185
      End
      Begin VB.TextBox txtCodigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2130
         TabIndex        =   9
         Top             =   240
         Width           =   1185
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Asume Trabajador %"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   1980
         Width           =   1455
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Asume Empresa %"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   1620
         Width           =   1305
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Plan EPS"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   675
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Derecho Habientes"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   930
         Width           =   1380
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Importe x Hijos > 18 Años"
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   1260
         Width           =   1800
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   2370
      TabIndex        =   7
      Top             =   7710
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"Frm_MantenimientoTrabajadoresEPS.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5115
      Left            =   30
      TabIndex        =   8
      Top             =   30
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   9022
      Version         =   "2.0"
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_MantenimientoTrabajadoresEPS.frx":01A6
      Column(2)       =   "Frm_MantenimientoTrabajadoresEPS.frx":026E
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_MantenimientoTrabajadoresEPS.frx":0312
      FormatStyle(2)  =   "Frm_MantenimientoTrabajadoresEPS.frx":044A
      FormatStyle(3)  =   "Frm_MantenimientoTrabajadoresEPS.frx":04FA
      FormatStyle(4)  =   "Frm_MantenimientoTrabajadoresEPS.frx":05AE
      FormatStyle(5)  =   "Frm_MantenimientoTrabajadoresEPS.frx":0686
      FormatStyle(6)  =   "Frm_MantenimientoTrabajadoresEPS.frx":073E
      ImageCount      =   0
      PrinterProperties=   "Frm_MantenimientoTrabajadoresEPS.frx":081E
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_MantenimientoTrabajadoresEPS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sTipo As String
Public Codigo As String
Public Descripcion As String
Dim strSQL As String

Private Sub Form_Load()
    CARGA_GRID
End Sub

Public Sub CARGA_GRID()
    On Error GoTo Fin
    
    sTipo = "V"
    
    strSQL = " EXEC RRHH_MANTENIMIENTO_TRABAJADORES_EPS '" & sTipo & "','','','',0,0,0,0"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Configurar_Grilla
    
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Error al Cargar Datos"
End Sub

Sub Configurar_Grilla()
    GridEX1.Columns("Tip_Trabajador").Width = 500
    GridEX1.Columns("Tip_Trabajador").Caption = "Tipo"
    
    GridEX1.Columns("Cod_Trabajador").Width = 800
    GridEX1.Columns("Cod_Trabajador").Caption = "Código"
    
    GridEX1.Columns("Trabajador").Width = 2000
    GridEX1.Columns("Trabajador").Caption = "Trabajador"
        
    GridEX1.Columns("Plan_EPS").Width = 800
    GridEX1.Columns("Plan_EPS").Caption = "Plan"
    
    GridEX1.Columns("Num_DerechoHab").Width = 1600
    GridEX1.Columns("Num_DerechoHab").Caption = "Derecho Habientes"
    
    GridEX1.Columns("Imp_Num_Hijos").Width = 1300
    GridEX1.Columns("Imp_Num_Hijos").Caption = "Hijos > 18 Años"
    
    GridEX1.Columns("Imp_Asume_Empresa").Width = 1500
    GridEX1.Columns("Imp_Asume_Empresa").Caption = "Asume Empresa"
    
    GridEX1.Columns("Imp_Asume_Trabajador").Width = 1500
    GridEX1.Columns("Imp_Asume_Trabajador").Caption = "Asume Trabajador"
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim Eliminar As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtCodigo.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtPlan.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            Eliminar = MsgBox("¿Está usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If Eliminar = vbYes Then
                sTipo = "D"
                Call SALVAR_DATOS
                Call CARGA_GRID
                sTipo = ""
            End If
        Case "GRABAR"
            Call SALVAR_DATOS
            Call CARGA_GRID
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_GRID
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
         Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub LIMPIA_DATOS()
    Me.txtCodigo.Text = ""
    Me.txtTrabajador.Text = ""
    Me.txtPlan.Text = ""
    Me.txtDerechoHab.Text = "0"
    Me.txtHijos.Text = "0"
    Me.txtAsumeEmpresa.Text = "0"
    Me.txtAsumeTrabajador.Text = "0"
End Sub

Public Sub HABILITA_DATOS()
    txtCodigo.Enabled = True
    txtPlan.Enabled = True
    txtDerechoHab.Enabled = True
    txtHijos.Enabled = True
    txtAsumeEmpresa.Enabled = True
    txtAsumeTrabajador.Enabled = True
    GridEX1.Enabled = False
End Sub

Public Sub INHABILITA_DATOS()
    txtCodigo.Enabled = False
    txtPlan.Enabled = False
    txtDerechoHab.Enabled = False
    txtHijos.Enabled = False
    txtAsumeEmpresa.Enabled = False
    txtAsumeTrabajador.Enabled = False
    GridEX1.Enabled = True
End Sub

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    On Error GoTo Fin

    strSQL = "EXEC RRHH_MANTENIMIENTO_TRABAJADORES_EPS '" & sTipo & "','" & Left(Trim(Me.txtCodigo.Text), 1) & "','" & Right(Trim(Me.txtCodigo.Text), 4) & "','" & Trim(Me.txtPlan.Text) & "'," & txtDerechoHab.Text & "," & txtHijos.Text & "," & txtAsumeEmpresa.Text & "," & txtAsumeTrabajador.Text & ""
 
    ExecuteSQL cCONNECT, strSQL

Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    On Error GoTo SALTO_ERROR
    
    If GridEX1.RowCount = 0 Then Exit Sub
    With GridEX1
        txtCodigo.Text = UCase(GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)) & UCase(GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index))
        txtTrabajador.Text = UCase(GridEX1.Value(GridEX1.Columns("Trabajador").Index))
        txtPlan.Text = UCase(GridEX1.Value(GridEX1.Columns("Plan_EPS").Index))
        txtDerechoHab.Text = UCase(GridEX1.Value(GridEX1.Columns("Num_DerechoHab").Index))
        txtHijos.Text = GridEX1.Value(GridEX1.Columns("Imp_Num_Hijos").Index)
        txtAsumeEmpresa.Text = GridEX1.Value(GridEX1.Columns("Imp_Asume_Empresa").Index)
        txtAsumeTrabajador.Text = GridEX1.Value(GridEX1.Columns("Imp_Asume_Trabajador").Index)
    End With
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodigo.Text) = "" Then
            Call Me.BUSCA_TRABAJADOR(3)
        Else
            Call Me.BUSCA_TRABAJADOR(1)
        End If
        txtPlan.SetFocus
    End If
End Sub

Public Sub BUSCA_TRABAJADOR(Tipo As Integer)
    Select Case Tipo
    Case 1:
        strSQL = "SELECT Apellido_Paterno +' '+Apellido_Materno +' '+ Nombre_Trabajador AS Trabajador FROM TG_OPERARIO WHERE Tip_Trabajador+Cod_Trabajador = '" & txtCodigo & "' AND Fec_Cese IS NULL AND Flg_Situacion_Eps = 'S'"
        txtTrabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        If Tipo = 2 Then
            oTipo.sQuery = "SELECT Tip_Trabajador+Cod_Trabajador AS Codigo, Apellido_Paterno +' '+Apellido_Materno +' '+ Nombre_Trabajador AS Trabajador FROM TG_OPERARIO WHERE Fec_Cese IS NULL AND Flg_Situacion_Eps = 'S' AND (Apellido_Paterno +' '+Apellido_Materno +' '+ Nombre_Trabajador) LIKE '%" & Trim(Me.txtTrabajador.Text) & "%' ORDER BY Cod_Trabajador"
        Else
            oTipo.sQuery = "SELECT Tip_Trabajador+Cod_Trabajador AS Codigo, Apellido_Paterno +' '+Apellido_Materno +' '+ Nombre_Trabajador AS Trabajador FROM TG_OPERARIO WHERE Fec_Cese IS NULL AND Flg_Situacion_Eps = 'S' ORDER BY (Apellido_Paterno +' '+Apellido_Materno +' '+ Nombre_Trabajador)"
        End If
        
        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtCodigo.Text = UCase(Trim(Codigo))
            Me.txtTrabajador.Text = UCase(Trim(Descripcion))
            Codigo = "": Descripcion = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
End Sub

Private Sub txtPlan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtPlan.Text) = "" Then
            Call Me.BUSCA_PLAN(2)
        Else
            Call Me.BUSCA_PLAN(1)
        End If
        txtDerechoHab.SetFocus
    End If
End Sub

Public Sub BUSCA_PLAN(Tipo As Integer)
    Select Case Tipo
    Case 1:
        strSQL = "SELECT Tipo_Plan FROM RH_Plan_EPS WHERE Tipo_Plan = '" & txtPlan & "'"
        txtPlan.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        oTipo.sQuery = "SELECT Tipo_Plan, Importe FROM RH_Plan_EPS ORDER BY Tipo_Plan"
        
        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtPlan.Text = Trim(Codigo)
            Codigo = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
End Sub

Private Sub txtDerechoHab_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        txtHijos.SetFocus
    Else
        Call SoloNumeros(txtDerechoHab, KeyAscii, False, 0, 5)
    End If
End Sub

Private Sub txtHijos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        txtAsumeEmpresa.SetFocus
    Else
        Call SoloNumeros(txtHijos, KeyAscii, True, 2, 8)
    End If
End Sub

Private Sub txtAsumeEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        txtAsumeTrabajador.SetFocus
    Else
        Call SoloNumeros(txtAsumeEmpresa, KeyAscii, False, 0, 5)
    End If
End Sub

Private Sub txtAsumeTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        MantFunc1.SetFocus
    Else
        Call SoloNumeros(txtAsumeTrabajador, KeyAscii, False, 0, 5)
    End If
End Sub

