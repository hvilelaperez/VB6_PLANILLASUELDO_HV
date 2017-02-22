VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form Frm_Mantenimiento_Amonestaciones 
   Caption         =   "Mantenimiento de Amonestaciones"
   ClientHeight    =   6840
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8850
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6840
   ScaleWidth      =   8850
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   5160
      Width           =   8535
      Begin VB.TextBox Txt_Codigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   1
         Top             =   600
         Width           =   6735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   840
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   2760
      TabIndex        =   2
      Top             =   6240
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"Frm_Mantenimiento_Amonestaciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5055
      Left            =   120
      TabIndex        =   6
      Top             =   120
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
      Column(1)       =   "Frm_Mantenimiento_Amonestaciones.frx":01A6
      Column(2)       =   "Frm_Mantenimiento_Amonestaciones.frx":026E
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Mantenimiento_Amonestaciones.frx":0312
      FormatStyle(2)  =   "Frm_Mantenimiento_Amonestaciones.frx":044A
      FormatStyle(3)  =   "Frm_Mantenimiento_Amonestaciones.frx":04FA
      FormatStyle(4)  =   "Frm_Mantenimiento_Amonestaciones.frx":05AE
      FormatStyle(5)  =   "Frm_Mantenimiento_Amonestaciones.frx":0686
      FormatStyle(6)  =   "Frm_Mantenimiento_Amonestaciones.frx":073E
      ImageCount      =   0
      PrinterProperties=   "Frm_Mantenimiento_Amonestaciones.frx":081E
   End
End
Attribute VB_Name = "Frm_Mantenimiento_Amonestaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sTipo As String


Public Sub CARGA_GRID()
On Error GoTo Fin

sTipo = "V"

strSQL = " EXEC RRHH_MANTENIMEINTO_TIPOS_AMONESTACION_SUSPENSION  '" & sTipo & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

Configurar_Grilla

Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Error al Cargar Datos"

End Sub

Sub Configurar_Grilla()
GridEX1.Columns("Codigo").Width = 780
GridEX1.Columns("Descripcion").Width = 6000
'GridEX1.Columns("Orden").Width = 780
End Sub
Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtDescripcion.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtDescripcion.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If ELIMINAR = vbYes Then
                sTipo = "D"
'                If VALIDA_DATOS Then
                    Call SALVAR_DATOS
                    Call CARGA_GRID
                    sTipo = ""
'                End If
            End If
        Case "GRABAR"
'            If VALIDA_DATOS Then
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                sTipo = ""
'            End If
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
'
'
Public Sub LIMPIA_DATOS()

    Me.Txt_Codigo.Text = ""
    Me.txtDescripcion.Text = ""
'    Me.TxtOrden.Text = ""

End Sub
Public Sub HABILITA_DATOS()
 
'        TxtOrden.Enabled = True
        txtDescripcion.Enabled = True
        GridEX1.Enabled = False
End Sub
'
Public Sub INHABILITA_DATOS()
'        TxtOrden.Enabled = False
        txtDescripcion.Enabled = False
        GridEX1.Enabled = True
End Sub

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    On Error GoTo Fin


        strSQL = "EXEC RRHH_MANTENIMEINTO_TIPOS_AMONESTACION_SUSPENSION '" & sTipo & "','" & Trim(Me.Txt_Codigo.Text) & "','" & Trim(Me.txtDescripcion.Text) & "'"
       
 
     ExecuteSQL cCONNECT, strSQL

Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
    
End Sub



Private Sub Form_Load()
sTipo = "V"
CARGA_GRID
End Sub


Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo SALTO_ERROR
    
    If GridEX1.RowCount = 0 Then Exit Sub

    
    With GridEX1
        Txt_Codigo.Text = UCase(GridEX1.Value(GridEX1.Columns("Codigo").Index))
        txtDescripcion.Text = UCase(GridEX1.Value(GridEX1.Columns("Descripcion").Index))
'        Me.TxtOrden.Text = UCase(GridEX1.Value(GridEX1.Columns("Orden").Index))
    End With

    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption


End Sub


Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        MantFunc1.SetFocus
    End If
End Sub

'Private Sub TxtOrden_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        KeyAscii = 0
'        MantFunc1.SetFocus
'    Else
'    Call SoloNumeros(TxtOrden, KeyAscii, False, 0)
'    End If
'End Sub
