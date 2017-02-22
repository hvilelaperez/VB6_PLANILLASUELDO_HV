VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form Frm_Mantenimiento_Articulo_Amonestacion 
   Caption         =   "Registro de Artículos e Incisos de Amonestación - Suspensión"
   ClientHeight    =   7875
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8670
   LinkTopic       =   "Form1"
   ScaleHeight     =   7875
   ScaleWidth      =   8670
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2025
      Left            =   30
      TabIndex        =   5
      Top             =   5130
      Width           =   8535
      Begin VB.TextBox txtDescripcionInciso 
         Enabled         =   0   'False
         Height          =   585
         Left            =   1770
         MaxLength       =   400
         TabIndex        =   3
         Top             =   1260
         Width           =   6525
      End
      Begin VB.TextBox txtNumeroInciso 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1770
         MaxLength       =   200
         TabIndex        =   2
         Top             =   930
         Width           =   6525
      End
      Begin VB.TextBox txtDescripcionArticulo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1770
         MaxLength       =   200
         TabIndex        =   1
         Top             =   600
         Width           =   6525
      End
      Begin VB.TextBox Txt_Codigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1770
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Descripción Inciso"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   1260
         Width           =   1305
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Número Inciso"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   930
         Width           =   1020
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Número Artículo"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   600
         Width           =   1155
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
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   2310
      TabIndex        =   4
      Top             =   7230
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"Frm_Mantenimiento_Articulo_Amonestacion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5055
      Left            =   30
      TabIndex        =   8
      Top             =   30
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   8916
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
      Column(1)       =   "Frm_Mantenimiento_Articulo_Amonestacion.frx":01A6
      Column(2)       =   "Frm_Mantenimiento_Articulo_Amonestacion.frx":026E
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Mantenimiento_Articulo_Amonestacion.frx":0312
      FormatStyle(2)  =   "Frm_Mantenimiento_Articulo_Amonestacion.frx":044A
      FormatStyle(3)  =   "Frm_Mantenimiento_Articulo_Amonestacion.frx":04FA
      FormatStyle(4)  =   "Frm_Mantenimiento_Articulo_Amonestacion.frx":05AE
      FormatStyle(5)  =   "Frm_Mantenimiento_Articulo_Amonestacion.frx":0686
      FormatStyle(6)  =   "Frm_Mantenimiento_Articulo_Amonestacion.frx":073E
      ImageCount      =   0
      PrinterProperties=   "Frm_Mantenimiento_Articulo_Amonestacion.frx":081E
   End
End
Attribute VB_Name = "Frm_Mantenimiento_Articulo_Amonestacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sTipo As String
Public Codigo As String
Public Descripcion As String
Dim strSQL As String

Private Sub Form_Load()
    sTipo = "V"
    CARGA_GRID
End Sub

Public Sub CARGA_GRID()
    On Error GoTo Fin
    
    sTipo = "V"
    
    strSQL = " EXEC RRHH_MANTENIMIENTO_ARTICULOS_AMONESTACION_SUSPENSION  '" & sTipo & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Configurar_grilla
    
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Error al Cargar Datos"
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim Eliminar As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtDescripcionArticulo.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtDescripcionArticulo.SetFocus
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
    Me.Txt_Codigo.Text = ""
    Me.txtDescripcionArticulo.Text = ""
    Me.txtNumeroInciso.Text = ""
    Me.txtDescripcionInciso.Text = ""
End Sub

Public Sub HABILITA_DATOS()
    txtDescripcionArticulo.Enabled = True
    Me.txtNumeroInciso.Enabled = True
    Me.txtDescripcionInciso.Enabled = True
    GridEX1.Enabled = False
End Sub

Public Sub INHABILITA_DATOS()
    txtDescripcionArticulo.Enabled = False
    Me.txtNumeroInciso.Enabled = False
    Me.txtDescripcionInciso.Enabled = False
    GridEX1.Enabled = True
End Sub

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    On Error GoTo Fin

    strSQL = "EXEC RRHH_MANTENIMIENTO_ARTICULOS_AMONESTACION_SUSPENSION '" & sTipo & "','" & Trim(Me.Txt_Codigo.Text) & "','" & Trim(Me.txtDescripcionArticulo.Text) & "','" & Trim(Me.txtNumeroInciso.Text) & "','" & Trim(Me.txtDescripcionInciso.Text) & "'"
 
    ExecuteSQL cCONNECT, strSQL

Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    On Error GoTo SALTO_ERROR
    
    If GridEX1.RowCount = 0 Then Exit Sub
    With GridEX1
        Txt_Codigo.Text = UCase(GridEX1.Value(GridEX1.Columns("Codigo").Index))
        txtDescripcionArticulo.Text = UCase(GridEX1.Value(GridEX1.Columns("Numero_Articulo").Index))
        txtNumeroInciso.Text = UCase(GridEX1.Value(GridEX1.Columns("Numero_Inciso").Index))
        txtDescripcionInciso.Text = GridEX1.Value(GridEX1.Columns("Descripcion_Inciso").Index)
    End With
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Sub Configurar_grilla()
    GridEX1.Columns("Codigo").Width = 600
    GridEX1.Columns("Numero_Articulo").Width = 1500
    GridEX1.Columns("Numero_Inciso").Width = 1500
    GridEX1.Columns("Descripcion_Inciso").Width = 5000
End Sub

Private Sub txtDescripcionArticulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        txtNumeroInciso.SetFocus
    End If
End Sub

Private Sub txtDescripcionInciso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        MantFunc1.SetFocus
    End If
End Sub

Private Sub txtNumeroInciso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        txtDescripcionInciso.SetFocus
    End If
End Sub
