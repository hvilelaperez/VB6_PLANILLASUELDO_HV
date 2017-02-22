VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmMantenimientoOtrosEstudios 
   Caption         =   "Mantenimiento Otros Estudios"
   ClientHeight    =   3675
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6525
   LinkTopic       =   "Form1"
   ScaleHeight     =   3675
   ScaleWidth      =   6525
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6375
      Begin VB.TextBox Txt_Codigo_Trabajador 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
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
         Height          =   285
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox Txt_Trabajador 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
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
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Top             =   600
         Width           =   4950
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   765
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   0
      TabIndex        =   9
      Top             =   960
      Width           =   6375
      Begin VB.OptionButton optAvanzado 
         Caption         =   "Avanzado"
         Height          =   255
         Left            =   3000
         TabIndex        =   18
         Top             =   1560
         Width           =   1215
      End
      Begin VB.OptionButton optIntermedio 
         Caption         =   "Intermedio"
         Height          =   255
         Left            =   1560
         TabIndex        =   17
         Top             =   1560
         Width           =   1095
      End
      Begin VB.OptionButton optBasico 
         Caption         =   "Basico"
         Height          =   255
         Left            =   360
         TabIndex        =   16
         Top             =   1560
         Width           =   855
      End
      Begin VB.TextBox txtCodTipoEstudio 
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox txtDesTipoEstudio 
         Height          =   285
         Left            =   1800
         TabIndex        =   4
         Top             =   240
         Width           =   2895
      End
      Begin VB.TextBox txtNivel 
         Height          =   285
         Left            =   1320
         TabIndex        =   7
         Top             =   1560
         Width           =   2415
      End
      Begin VB.TextBox txtCentroEstudio 
         Height          =   285
         Left            =   1320
         TabIndex        =   6
         Top             =   1080
         Width           =   3375
      End
      Begin VB.TextBox txtCurso 
         Height          =   285
         Left            =   1320
         TabIndex        =   5
         Top             =   660
         Width           =   3375
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Estudio"
         Height          =   195
         Left            =   360
         TabIndex        =   13
         Top             =   240
         Width           =   885
      End
      Begin VB.Label lblNivel 
         Caption         =   "Nivel"
         Height          =   255
         Left            =   360
         TabIndex        =   12
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Cent.Estudio"
         Height          =   255
         Left            =   360
         TabIndex        =   11
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Curso"
         Height          =   195
         Left            =   360
         TabIndex        =   10
         Top             =   660
         Width           =   405
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1800
      TabIndex        =   8
      Top             =   3120
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMantenimientoOtrosEstudios.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMantenimientoOtrosEstudios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL  As String

Public sopcion As String
Public scod_fabrica As String
Public stip_Trabajador As String
Public Codigo As String
Public Descripcion As String
Public Sec As Integer





Private Sub Form_Load()
    Me.optBasico.Visible = False
    Me.optIntermedio.Visible = False
    Me.optAvanzado.Visible = False
    Me.txtNivel.Visible = False
    Me.lblNivel.Visible = False
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        SALVAR_DATOS
        Unload Me
    Case "CANCELAR"
        Unload Me
End Select
End Sub



Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
    If Me.optBasico Then
        txtNivel = "BASICO"
    ElseIf Me.optIntermedio Then
        txtNivel = "INTERMEDIO"
    ElseIf Me.optAvanzado Then
        txtNivel = "AVANZADO"
    End If
    
    
    Screen.MousePointer = vbHourglass

''''''''''''''''''''


        strSQL = "EXEC Rh_Actualiza_Otros_Estudios '" & _
        sopcion & "','" & _
        scod_fabrica & "','" & _
        stip_Trabajador & "','" & _
        Me.Txt_Codigo_Trabajador & "','" & _
        Me.txtCodTipoEstudio & "','" & _
        Sec & "','" & _
        Me.txtCurso & "','" & _
        Me.txtCentroEstudio & "','" & _
        Me.txtNivel & "'"


        ExecuteCommandSQL cCONNECT, strSQL

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con Èxito.", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault

    ErrorHandler Err, "Salvar_Datos"
End Sub



Private Sub txtCentroEstudio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtCodTipoEstudio = "02" Then
            Me.txtNivel.SetFocus
            SelectionText Me.txtNivel
        End If
    End If
End Sub

Private Sub txtCodTipoEstudio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodTipoEstudio.Text) = "" Then
            Call Me.BuscaTipo(3)
        Else
            Call Me.BuscaTipo(1)
        End If
    End If

End Sub

Private Sub txtCurso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtCentroEstudio.SetFocus
        SelectionText Me.txtCentroEstudio
    End If
End Sub

Private Sub txtDesTipoEstudio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDesTipoEstudio.Text) = "" Then
        Call Me.BuscaTipo(3)
      Else
         Call Me.BuscaTipo(2)
      End If
    End If
End Sub

Public Sub BuscaTipo(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset

    
    strSQL = " SELECT RTRIM(Cod_Tipo) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM rh_nivel_otros_estudios WHERE "
    Me.txtCodTipoEstudio = Trim(txtCodTipoEstudio)
    Me.txtDesTipoEstudio = Trim(txtDesTipoEstudio)
    'sField = txtCod_Modulo
    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_Tipo   like '%" & Trim(txtCodTipoEstudio.Text) & "%'  "
    Case 2: strSQL = strSQL & " Descripcion  like '%" & Trim(txtDesTipoEstudio.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Tipo) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM rh_nivel_otros_estudios  "
    End Select
    
    
    txtCodTipoEstudio = ""
    txtDesTipoEstudio = ""
    With frmBusqGeneral
        Set .oParent = Me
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
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If Codigo <> "" Then
            txtCodTipoEstudio = RTrim(Codigo)
            txtDesTipoEstudio = RTrim(Descripcion)
            txtCurso.SetFocus
            SelectionText Me.txtCurso
            If Codigo = "01" Then
                Me.txtNivel.Visible = False
                Me.lblNivel.Visible = False
                Me.txtNivel.Text = ""
                Me.lblNivel = ""
                Me.optBasico.Visible = True
                Me.optIntermedio.Visible = True
                Me.optAvanzado.Visible = True

            ElseIf Codigo = "02" Then
                Me.optBasico.Visible = False
                Me.optIntermedio.Visible = False
                Me.optAvanzado.Visible = False
                
                Me.txtNivel.Visible = True
                Me.lblNivel.Visible = True
            End If
        End If
        

    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing

End Sub



Private Sub txtNivel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.FunctButt1.SetFocus
    End If
End Sub
