VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmMantenimientoUnidad_Referencial 
   Caption         =   "Mantenimiento de Unidad Referencial"
   ClientHeight    =   6300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7290
   LinkTopic       =   "Form1"
   ScaleHeight     =   6300
   ScaleWidth      =   7290
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4725
      TabIndex        =   8
      Top             =   5415
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~DETALLE~Verdadero~Verdadero~&Ver Detalle~0~0~1~~0~Falso~Falso~&Ver Detalle~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame fraCargos 
      Caption         =   "Unidad Referencial"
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
      Left            =   180
      TabIndex        =   5
      Top             =   120
      Width           =   6885
      Begin GridEX20.GridEX gexAgenteCarga 
         Height          =   3345
         Left            =   0
         TabIndex        =   6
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
         Column(1)       =   "frmMantenimientoUnidad_Referencial.frx":0000
         Column(2)       =   "frmMantenimientoUnidad_Referencial.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmMantenimientoUnidad_Referencial.frx":016C
         FormatStyle(2)  =   "frmMantenimientoUnidad_Referencial.frx":02A4
         FormatStyle(3)  =   "frmMantenimientoUnidad_Referencial.frx":0354
         FormatStyle(4)  =   "frmMantenimientoUnidad_Referencial.frx":0408
         FormatStyle(5)  =   "frmMantenimientoUnidad_Referencial.frx":04E0
         FormatStyle(6)  =   "frmMantenimientoUnidad_Referencial.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmMantenimientoUnidad_Referencial.frx":0678
      End
   End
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
      Height          =   1230
      Left            =   180
      TabIndex        =   2
      Top             =   4005
      Width           =   6900
      Begin VB.TextBox txtDescripcion 
         Height          =   285
         Left            =   1065
         TabIndex        =   1
         Top             =   720
         Width           =   4725
      End
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   1065
         MaxLength       =   3
         TabIndex        =   0
         Top             =   285
         Width           =   630
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   135
         TabIndex        =   4
         Top             =   705
         Width           =   840
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   150
         TabIndex        =   3
         Top             =   345
         Width           =   495
      End
   End
   Begin Mantenimientos.MantFunc MantFunc2 
      Height          =   540
      Left            =   840
      TabIndex        =   7
      Top             =   5415
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmMantenimientoUnidad_Referencial.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
End
Attribute VB_Name = "frmMantenimientoUnidad_Referencial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Stipo As String
Public strSQL As String
Public sql As String
Public codigo As String
Public Descripcion As String

Private Sub Form_Load()
Call CARGA_GRID
Call INHABILITA_DATOS
End Sub

Sub CARGA_GRID()
    
    strSQL = "EXEC TG_Muestra_Unidad_referencial"
    
    Set gexAgenteCarga.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    SetGeneralGridEX gexAgenteCarga, 0, 1
    
    If Me.gexAgenteCarga.RowCount > 0 Then
    Call CARGA_DATOS
    End If
    
End Sub

Public Sub LIMPIA_DATOS()
    Me.txtCodigo.Text = ""
    Me.txtDescripcion.Text = ""
End Sub

Public Sub HABILITA_DATOS()
    Me.txtCodigo.Enabled = True
    Me.txtDescripcion.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Me.txtCodigo.Enabled = False
    Me.txtDescripcion.Enabled = False
End Sub

Sub SALVAR_DATOS()
    Dim strSQL As String
    On Error GoTo Salvar_DatosErr
 
    strSQL = "EXEC AS_Man_UNIDAD_REFERENCIAL '" & Stipo & "','" & Trim(txtCodigo.Text) & "','" & Trim(txtDescripcion.Text) & "'"
      
    ExecuteCommandSQL cCONNECT, strSQL

    Dim amensaje As New clsMessages
    amensaje.codigo = CodeMsg.kMESSAGE_INF_DATA_SAVE
    Informa "", amensaje
    
    Exit Sub
Salvar_DatosErr:
    ErrorHandler Err, "Salvar_Datos"
End Sub

Public Sub CARGA_DATOS()
    If Me.gexAgenteCarga.RowCount > 0 Then
        Me.txtCodigo.Text = gexAgenteCarga.Value(gexAgenteCarga.Columns("Codigo").Index)
        Me.txtDescripcion.Text = gexAgenteCarga.Value(gexAgenteCarga.Columns("descripcion").Index)
    End If
    gexAgenteCarga.Columns("Codigo").Width = 1500
    gexAgenteCarga.Columns("descripcion").Width = 3500
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "DETALLE"
If gexAgenteCarga.RowCount = 0 Then Exit Sub
frmMantenimientoUnidad_Referencial_Detalle.scod_unid_referencial = gexAgenteCarga.Value(gexAgenteCarga.Columns("Codigo").Index)

frmMantenimientoUnidad_Referencial_Detalle.mostrar
frmMantenimientoUnidad_Referencial_Detalle.Show 1
End Select
End Sub

Private Sub MantFunc2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Dim ELIMINAR As Integer
    Dim vRow As Long
    Select Case ActionName
        Case "ADICIONAR"
            Stipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            txtCodigo.SetFocus
            HabilitaMant Me.MantFunc2, "GRABAR/DESHACER"
        Case "MODIFICAR"
            Stipo = "U"
            Call HABILITA_DATOS
            HabilitaMant Me.MantFunc2, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Combinación-Detalle")
            If ELIMINAR = vbYes Then
                Stipo = "D"
                Call SALVAR_DATOS
                Call CARGA_GRID
                Stipo = ""
            End If
        Case "GRABAR"
            Call SALVAR_DATOS
            Call CARGA_GRID
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc2, "ADICIONAR/MODIFICAR/ELIMINAR"
            Stipo = ""
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc2, "ADICIONAR/MODIFICAR/ELIMINAR"
            Stipo = ""
         Case "SALIR"
            Unload Me
      End Select
End Sub

Private Sub gexAgenteCarga_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call CARGA_DATOS
End Sub


