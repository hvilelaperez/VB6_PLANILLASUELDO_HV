VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form Frm_MantenimientoPorcentajeLBS 
   Caption         =   "Porcentajes de LBS"
   ClientHeight    =   6090
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8625
   LinkTopic       =   "Form1"
   ScaleHeight     =   6090
   ScaleWidth      =   8625
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1725
      Left            =   30
      TabIndex        =   0
      Top             =   3690
      Width           =   8535
      Begin VB.TextBox txtPorcEfectivo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   9
         Top             =   1320
         Width           =   735
      End
      Begin VB.TextBox txtPorcPrendas 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   7
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox txtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Top             =   600
         Width           =   6735
      End
      Begin VB.TextBox txtCodigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "% Efectivo"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   1320
         Width           =   750
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "% Prendas"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   960
         Width           =   750
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Descripción"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   840
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código"
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   495
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   2670
      TabIndex        =   5
      Top             =   5460
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"Frm_MantenimientoPorcentajeLBS.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3615
      Left            =   30
      TabIndex        =   6
      Top             =   30
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   6376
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
      Column(1)       =   "Frm_MantenimientoPorcentajeLBS.frx":01A6
      Column(2)       =   "Frm_MantenimientoPorcentajeLBS.frx":026E
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_MantenimientoPorcentajeLBS.frx":0312
      FormatStyle(2)  =   "Frm_MantenimientoPorcentajeLBS.frx":044A
      FormatStyle(3)  =   "Frm_MantenimientoPorcentajeLBS.frx":04FA
      FormatStyle(4)  =   "Frm_MantenimientoPorcentajeLBS.frx":05AE
      FormatStyle(5)  =   "Frm_MantenimientoPorcentajeLBS.frx":0686
      FormatStyle(6)  =   "Frm_MantenimientoPorcentajeLBS.frx":073E
      ImageCount      =   0
      PrinterProperties=   "Frm_MantenimientoPorcentajeLBS.frx":081E
   End
End
Attribute VB_Name = "Frm_MantenimientoPorcentajeLBS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim stipo As String

Private Sub Form_Load()
stipo = "V"
CARGA_GRID
End Sub

Public Sub CARGA_GRID()
On Error GoTo Fin

stipo = "V"

strSQL = " EXEC RRHH_MANTENIMIENTO_PORCENTAJE_LBS '" & stipo & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

Configurar_Grilla

Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Error al Cargar Datos"
End Sub

Sub Configurar_Grilla()
GridEX1.Columns("Codigo").Width = 780
GridEX1.Columns("Descripcion").Width = 3000
GridEX1.Columns("Porcentaje_Prenda").Width = 2000
GridEX1.Columns("Porcentaje_Efectivo").Width = 2000
GridEX1.Columns("Codigo").TextAlignment = jgexAlignCenter
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim Eliminar As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            stipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtDescripcion.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            stipo = "U"
            Call HABILITA_DATOS
            Me.txtDescripcion.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            Eliminar = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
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
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            stipo = ""
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_GRID
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            stipo = ""
         Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub LIMPIA_DATOS()
    Me.txtCodigo.Text = ""
    Me.txtDescripcion.Text = ""
    Me.txtPorcPrendas.Text = "0"
    Me.txtPorcEfectivo.Text = "0"
End Sub

Public Sub HABILITA_DATOS()
    txtDescripcion.Enabled = True
    txtPorcPrendas.Enabled = True
    txtPorcEfectivo.Enabled = True
    GridEX1.Enabled = False
End Sub

Public Sub INHABILITA_DATOS()
    txtDescripcion.Enabled = False
    txtPorcPrendas.Enabled = False
    txtPorcEfectivo.Enabled = False
    GridEX1.Enabled = True
End Sub

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    On Error GoTo Fin

    strSQL = "EXEC RRHH_MANTENIMIENTO_PORCENTAJE_LBS '" & stipo & "','" & Trim(Me.txtCodigo.Text) & "','" & Trim(Me.txtDescripcion.Text) & "'," & CDbl(Me.txtPorcPrendas.Text) & "," & CDbl(Me.txtPorcEfectivo.Text) & ""
 
    ExecuteSQL cCONNECT, strSQL
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo SALTO_ERROR
    
    If GridEX1.RowCount = 0 Then Exit Sub
    
    With GridEX1
        txtCodigo.Text = UCase(GridEX1.Value(GridEX1.Columns("Codigo").Index))
        txtDescripcion.Text = UCase(GridEX1.Value(GridEX1.Columns("Descripcion").Index))
        txtPorcPrendas.Text = UCase(GridEX1.Value(GridEX1.Columns("Porcentaje_Prenda").Index))
        txtPorcEfectivo.Text = UCase(GridEX1.Value(GridEX1.Columns("Porcentaje_Efectivo").Index))
    End With

    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        txtPorcPrendas.SetFocus
    End If
End Sub

Private Sub txtPorcEfectivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       MantFunc1.SetFocus
    Else
       Call SoloNumeros(Me.txtPorcEfectivo, KeyAscii, False, 0, 3)
    End If

End Sub

Private Sub txtPorcPrendas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       txtPorcEfectivo.SetFocus
    Else
       Call SoloNumeros(Me.txtPorcPrendas, KeyAscii, False, 0, 3)
    End If
End Sub
