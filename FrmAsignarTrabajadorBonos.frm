VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmAsignarTrabajadorBonos 
   Caption         =   "Asignación de Trabajadores Para Pago de Bonos"
   ClientHeight    =   8700
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11130
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8700
   ScaleWidth      =   11130
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkTodos 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000001&
      Caption         =   "MARCAR TODOS"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000004&
      Height          =   195
      Left            =   8940
      TabIndex        =   8
      Top             =   990
      Width           =   1605
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   945
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11055
      Begin VB.OptionButton optBusqueda 
         Caption         =   "POR AREA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Index           =   0
         Left            =   150
         TabIndex        =   7
         Tag             =   "1"
         Top             =   270
         Value           =   -1  'True
         Width           =   2085
      End
      Begin VB.TextBox TxtNom_Trabajador 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   3270
         TabIndex        =   6
         Top             =   570
         Width           =   4575
      End
      Begin VB.TextBox TxtCod_Trabajador 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   2460
         TabIndex        =   5
         Top             =   570
         Width           =   795
      End
      Begin VB.OptionButton optBusqueda 
         Caption         =   "POR TRABAJADOR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Index           =   1
         Left            =   150
         TabIndex        =   4
         Tag             =   "2"
         Top             =   615
         Width           =   1995
      End
      Begin VB.TextBox txtDesArea 
         Height          =   285
         Left            =   3270
         TabIndex        =   1
         Top             =   240
         Width           =   4575
      End
      Begin VB.TextBox txtCodArea 
         Height          =   285
         Left            =   2460
         TabIndex        =   0
         Top             =   240
         Width           =   795
      End
      Begin VB.CommandButton cmdBuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&BUSCAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   8520
         Picture         =   "FrmAsignarTrabajadorBonos.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   180
         Width           =   1635
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2910
      Left            =   30
      TabIndex        =   9
      Top             =   1230
      Width           =   11010
      _ExtentX        =   19420
      _ExtentY        =   5133
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      HeaderFontName  =   "Verdana"
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmAsignarTrabajadorBonos.frx":0102
      Column(2)       =   "FrmAsignarTrabajadorBonos.frx":01CA
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmAsignarTrabajadorBonos.frx":026E
      FormatStyle(2)  =   "FrmAsignarTrabajadorBonos.frx":03A6
      FormatStyle(3)  =   "FrmAsignarTrabajadorBonos.frx":0456
      FormatStyle(4)  =   "FrmAsignarTrabajadorBonos.frx":050A
      FormatStyle(5)  =   "FrmAsignarTrabajadorBonos.frx":05E2
      FormatStyle(6)  =   "FrmAsignarTrabajadorBonos.frx":069A
      FormatStyle(7)  =   "FrmAsignarTrabajadorBonos.frx":077A
      FormatStyle(8)  =   "FrmAsignarTrabajadorBonos.frx":0826
      ImageCount      =   0
      PrinterProperties=   "FrmAsignarTrabajadorBonos.frx":08D6
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   7320
      TabIndex        =   10
      Top             =   8130
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmAsignarTrabajadorBonos.frx":0AAE
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   360
      Left            =   9810
      TabIndex        =   12
      Top             =   4200
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   635
      Custom          =   "0~0~ASIGNAR~Verdadero~Verdadero~ASIGNAR~0~0~1~~0~Falso~Falso~ASIGNAR~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   330
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX2 
      Height          =   3435
      Left            =   30
      TabIndex        =   13
      Top             =   4590
      Width           =   10995
      _ExtentX        =   19394
      _ExtentY        =   6059
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      RowHeight       =   20
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      HeaderFontName  =   "Verdana"
      HeaderFontBold  =   -1  'True
      HeaderFontSize  =   6.75
      HeaderFontWeight=   700
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   270
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmAsignarTrabajadorBonos.frx":0B9A
      Column(2)       =   "FrmAsignarTrabajadorBonos.frx":0C62
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmAsignarTrabajadorBonos.frx":0D06
      FormatStyle(2)  =   "FrmAsignarTrabajadorBonos.frx":0E2E
      FormatStyle(3)  =   "FrmAsignarTrabajadorBonos.frx":0EDE
      FormatStyle(4)  =   "FrmAsignarTrabajadorBonos.frx":0F92
      FormatStyle(5)  =   "FrmAsignarTrabajadorBonos.frx":106A
      FormatStyle(6)  =   "FrmAsignarTrabajadorBonos.frx":1122
      ImageCount      =   0
      PrinterProperties=   "FrmAsignarTrabajadorBonos.frx":1202
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "TRABAJADORES SELECCIONADOS"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   11
      Top             =   4350
      Width           =   3315
   End
End
Attribute VB_Name = "FrmAsignarTrabajadorBonos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Private Scod_Fabrica As String
Private strSQL As String

Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    Me.FunctButt1.FunctionsUser = sSeguridad
    Me.FunctButt2.FunctionsUser = sSeguridad

    strSQL = "SELECT Cod_Fabrica FROM TG_FABRICA"
    Scod_Fabrica = Trim(DevuelveCampo(strSQL, cCONNECT))
    Call Mostrar_Operarios_Seleccionados
End Sub

Private Sub cmdBuscar_Click()
    Call mostrar
End Sub

Private Sub chkTodos_Click()
    Dim Rs As New ADODB.Recordset
    Dim valor As Boolean
    Dim i As Long
    
    If GridEX1.RowCount < 1 Then Exit Sub
    If chkTodos.Value = Checked Then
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

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ELIMINAR"
            Call ELIMINAR_DATOS
        Case "CATEGORIA"
            Call ACTUALIZAR_DATOS
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ASIGNAR"
            Call GUARDAR_DATOS
            chkTodos.Value = False
            Call chkTodos_Click
    End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If ColIndex > 0 And ColIndex <= 7 Then
        Cancel = True
        Exit Sub
    End If
End Sub

Private Sub GridEX1_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
    If ColIndex > 0 And ColIndex <= 7 Then
        Cancel = True
        Exit Sub
    End If
End Sub

Private Sub GridEX2_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If ColIndex > 0 And ColIndex <= 5 Then
        Cancel = True
        Exit Sub
    End If
End Sub

Private Sub GridEX2_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
    If ColIndex > 0 And ColIndex <= 5 Then
        Cancel = True
        Exit Sub
    End If
End Sub

Private Sub optBusqueda_Click(Index As Integer)
    If optBusqueda(0).Value = True Then
        txtCodArea.Enabled = True
        txtDesArea.Enabled = True
        TxtCod_Trabajador.Enabled = False
        TxtNom_Trabajador.Enabled = False
        txtCodArea.SetFocus
        
    ElseIf optBusqueda(1).Value = True Then
        TxtCod_Trabajador.Enabled = True
        TxtNom_Trabajador.Enabled = True
        txtCodArea.Enabled = False
        txtDesArea.Enabled = False
        TxtCod_Trabajador.SetFocus
    End If
    Call Limpiar
End Sub

Private Sub Limpiar()
    txtCodArea.Text = ""
    txtDesArea.Text = ""
    TxtCod_Trabajador.Text = ""
    TxtNom_Trabajador.Text = ""
End Sub

Private Sub txtCodArea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodArea.Text) = "" Then
            Call Me.BUSCA_AREA(3)
        Else
            Call Me.BUSCA_AREA(1)
        End If
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub txtDesArea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_AREA(2)
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub txtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.TxtCod_Trabajador.Text) = "" Then
            Call Me.BUSCA_OPERARIO(3)
        Else
            Call Me.BUSCA_OPERARIO(1)
        End If
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_OPERARIO(2)
        cmdBuscar.SetFocus
    End If
End Sub

Public Sub BUSCA_AREA(Tipo As Integer)
    Select Case Tipo
    Case 1:
        strSQL = "SELECT A.RH_Des_Area as 'Descripción' FROM RH_CAP_AREA A INNER JOIN PRECOTEX_TEXTIL..TX_USUARIO_AREA_BONOS_PROD B ON A.RH_Cod_Area = B.RH_Cod_Area WHERE B.Cod_Usuario = '" & vusu & "' AND A.RH_Cod_Area = '" & Trim(Me.txtCodArea.Text) & "' ORDER BY A.RH_Des_Area"
        Me.txtDesArea.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        If Tipo = 2 Then
            oTipo.sQuery = "SELECT A.RH_Cod_Area as 'Código', A.RH_Des_Area as 'Descripción' FROM RH_CAP_AREA A INNER JOIN PRECOTEX_TEXTIL..TX_USUARIO_AREA_BONOS_PROD B ON A.RH_Cod_Area = B.RH_Cod_Area WHERE B.Cod_Usuario = '" & vusu & "' AND A.RH_Des_Area LIKE '%" & Trim(Me.txtDesArea.Text) & "%' ORDER BY A.RH_Cod_Area"
        Else
            oTipo.sQuery = "SELECT A.RH_Cod_Area as 'Código', A.RH_Des_Area as 'Descripción' FROM RH_CAP_AREA A INNER JOIN PRECOTEX_TEXTIL..TX_USUARIO_AREA_BONOS_PROD B ON A.RH_Cod_Area = B.RH_Cod_Area WHERE B.Cod_Usuario = '" & vusu & "' ORDER BY A.RH_Des_Area"
        End If
        
        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtCodArea.Text = Trim(Codigo)
            Me.txtDesArea.Text = Trim(Descripcion)
            Codigo = "": Descripcion = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
End Sub

Public Sub BUSCA_OPERARIO(Tipo As Integer)
    Dim oTipo As New frmBusqGeneral
    
    Select Case Tipo
        Case 1:
            strSQL = "SELECT  TRABAJADOR FROM vTG_OPERARIO WHERE  CODIGO = '" & Trim(TxtCod_Trabajador.Text) & "'"
            TxtNom_Trabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
            Dim Rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.sQuery = "SELECT CODIGO, TRABAJADOR FROM vTG_OPERARIO WHERE  TRABAJADOR LIKE '%" & Trim(Me.TxtNom_Trabajador.Text) & "%'"
            Else
                oTipo.sQuery = "SELECT CODIGO, TRABAJADOR FROM vTG_OPERARIO ORDER BY CENTRO_COSTO, TRABAJADOR"
            End If
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                TxtCod_Trabajador.Text = Codigo
                TxtNom_Trabajador.Text = Descripcion
            End If
            Set oTipo = Nothing
            Set Rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
End Sub

Sub mostrar()
    Dim Opcion As String
    
On Error GoTo Fin
    If optBusqueda(0).Value = True Then Opcion = "A" Else Opcion = "T"
    
    strSQL = "RH_MUESTRA_TRABAJADORES_AREA_RRHH '" & Scod_Fabrica & "','" & TxtCod_Trabajador.Text & "','" & txtCodArea.Text & "','" & Opcion & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.SetFocus
    CONFIGURA_GRILLA
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub CONFIGURA_GRILLA()
    GridEX1.Columns("Tip_Trabajador").Width = 550
    GridEX1.Columns("Tip_Trabajador").Caption = "Tipo"
    
    GridEX1.Columns("Cod_Trabajador").Width = 900
    GridEX1.Columns("Cod_Trabajador").Caption = "Código"
    
    GridEX1.Columns("Apellido_Paterno").Width = 1500
    GridEX1.Columns("Apellido_Paterno").Caption = "Apellido Paterno"
    
    GridEX1.Columns("Apellido_Materno").Width = 1500
    GridEX1.Columns("Apellido_Materno").Caption = "Apellido Materno"
    
    GridEX1.Columns("Nombre_Trabajador").Width = 2000
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    
    GridEX1.Columns("Ocupacion").Width = 2500
    GridEX1.Columns("Ocupacion").Caption = "Cargo"
    
    GridEX1.Columns("Fec_Ingreso").Width = 1200
    
    GridEX1.Columns("Sel").ColumnType = jgexCheckBox
    GridEX1.Columns("Sel").Visible = True
    GridEX1.Columns("Sel").EditType = jgexEditCheckBox
    GridEX1.Columns("Sel").Width = 500
End Sub

Private Sub Mostrar_Operarios_Seleccionados()
    Dim c As Integer
    Dim colCodigo As JSColumn
    
    strSQL = "RH_MUESTRA_TRABAJADORES_ASIGNA_BONO '" & Scod_Fabrica & "'"
    Set GridEX2.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

    If GridEX2.RowCount > 0 Then
        With GridEX2
            .Columns("Area").Visible = False
            
            For c = 1 To .Columns.Count
                .Columns(c).HeaderAlignment = jgexAlignCenter
                .Columns(c).TextAlignment = jgexAlignCenter
            Next c
            
            With .Columns("Tip_Trabajador")
                .Caption = "TIPO"
                .Width = 800
                .TextAlignment = jgexAlignCenter
            End With
            With .Columns("Cod_Trabajador")
                .Caption = "CODIGO"
                .Width = 850
                .TextAlignment = jgexAlignLeft
            End With
            With .Columns("Nombre")
                .Caption = "NOMBRES"
                .Width = 3500
                .TextAlignment = jgexAlignLeft
            End With
            With .Columns("Ocupacion")
                .Caption = "CARGO"
                .Width = 3000
                .TextAlignment = jgexAlignLeft
            End With
            With .Columns("Cod_Categoria")
                .Caption = "CATEGORIA"
                .Width = 1000
                .TextAlignment = jgexAlignCenter
            End With
            With .Columns("Sel")
                .Caption = "SEL"
                .ColumnType = jgexCheckBox
                .Visible = True
                .EditType = jgexEditCheckBox
                .Width = 500
            End With
            
            Dim oGroup01 As GridEX20.JSGroup
            
            Set oGroup01 = .Groups.Add(.Columns("Area").Index, jgexSortAscending)
            
            .BackColorRowGroup = &H8000000F
'            If CBool(chkExpandir.Value) = True Then
'                .DefaultGroupMode = jgexDGMExpanded
'            Else
                .DefaultGroupMode = jgexDGMCollapsed
'            End If
            .ForeColorRowGroup = vbBlue
            
            .GroupFooterStyle = jgexTotalsGroupFooter
            Set colCodigo = .Columns("Cod_Trabajador")
            With colCodigo
                .AggregateFunction = jgexCount
                .TotalRowPrefix = "TOTAL: "
            End With
        End With
    End If
End Sub

Sub GUARDAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim oRs As New ADODB.Recordset
    Dim strSQL As String
    Dim Tipo As String
    
On Error GoTo Guardar_DatosErr
    Tipo = "I"
    
    Con.ConnectionString = cCONNECT
    Con.Open
            
    GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    
    oRs.MoveFirst
    Do While Not oRs.EOF
        If oRs!SEL <> 0 Then
            Con.BeginTrans
            strSQL = "EXEC RH_MAN_TRABAJADORES_ASIGNA_BONO '" & _
            Tipo & "', '" & Scod_Fabrica & "','" & oRs!Tip_Trabajador & "','" & oRs!Cod_Trabajador & "'"
            
            Con.Execute strSQL
            Con.CommitTrans
        End If
        oRs.MoveNext
    Loop
    
    Call Mostrar_Operarios_Seleccionados
    Set Con = Nothing
    Exit Sub
Guardar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Guardar_Datos"
End Sub

Sub ELIMINAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim oRs As New ADODB.Recordset
    Dim strSQL As String
    Dim Tipo As String
    
On Error GoTo Guardar_DatosErr
    
    Tipo = "D"
    Con.ConnectionString = cCONNECT
    Con.Open
    
    GridEX2.Update
    Set oRs = GridEX2.ADORecordset
    
    oRs.MoveFirst
    Do While Not oRs.EOF
        If oRs!SEL <> 0 Then
            Con.BeginTrans
            strSQL = "EXEC RH_MAN_TRABAJADORES_ASIGNA_BONO '" & _
            Tipo & "', '" & Scod_Fabrica & "','" & oRs!Tip_Trabajador & "','" & oRs!Cod_Trabajador & "'"
            
            Con.Execute strSQL
            Con.CommitTrans
        End If
        oRs.MoveNext
    Loop
    
    Call Mostrar_Operarios_Seleccionados
    Set Con = Nothing
    Exit Sub
Guardar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Eliminar_Datos"
End Sub

Sub ACTUALIZAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim oRs As New ADODB.Recordset
    Dim strSQL As String
    Dim Tipo As String
    
On Error GoTo Guardar_DatosErr
    
    Tipo = "U"
    Con.ConnectionString = cCONNECT
    Con.Open
        
    GridEX2.Update
    Set oRs = GridEX2.ADORecordset
    
    oRs.MoveFirst
    Do While Not oRs.EOF
        If oRs!SEL <> 0 Then
            Con.BeginTrans
            strSQL = "EXEC RH_MAN_TRABAJADORES_ASIGNA_BONO '" & _
            Tipo & "', '" & Scod_Fabrica & "','" & oRs!Tip_Trabajador & "','" & oRs!Cod_Trabajador & "','" & oRs!Cod_Categoria & "'"
            
            Con.Execute strSQL
            Con.CommitTrans
        End If
        oRs.MoveNext
    Loop
    
    Call Mostrar_Operarios_Seleccionados
    Set Con = Nothing
    Exit Sub
Guardar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Eliminar_Datos"
End Sub
