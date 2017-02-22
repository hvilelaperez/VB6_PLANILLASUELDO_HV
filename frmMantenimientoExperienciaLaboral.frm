VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMantenimientoExperienciaLaboral 
   Caption         =   "Mantenimiento Experiencia Laboral"
   ClientHeight    =   4500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6480
   LinkTopic       =   "Form1"
   ScaleHeight     =   4500
   ScaleWidth      =   6480
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   0
      TabIndex        =   11
      Top             =   1080
      Width           =   6375
      Begin VB.TextBox txtCargo 
         Height          =   285
         Left            =   1320
         TabIndex        =   4
         Top             =   780
         Width           =   3375
      End
      Begin VB.TextBox txtJefeInmediato 
         Height          =   285
         Left            =   1320
         TabIndex        =   5
         Top             =   1200
         Width           =   3375
      End
      Begin VB.TextBox txtMotivoCese 
         Height          =   285
         Left            =   1320
         TabIndex        =   8
         Top             =   2160
         Width           =   2415
      End
      Begin VB.TextBox txtEmpresa 
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Top             =   360
         Width           =   3375
      End
      Begin MSComCtl2.DTPicker dtpFechaInicio 
         Height          =   255
         Left            =   1320
         TabIndex        =   6
         Top             =   1680
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   450
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         Format          =   64094211
         CurrentDate     =   39206
      End
      Begin MSComCtl2.DTPicker dtpFechaFin 
         Height          =   255
         Left            =   3360
         TabIndex        =   7
         Top             =   1680
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   450
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         Format          =   64094211
         CurrentDate     =   39206
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cargo"
         Height          =   195
         Left            =   360
         TabIndex        =   17
         Top             =   780
         Width           =   420
      End
      Begin VB.Label Label1 
         Caption         =   "Jefe Inmed."
         Height          =   255
         Left            =   360
         TabIndex        =   16
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label Label6 
         Caption         =   "Motivo Cese"
         Height          =   255
         Left            =   360
         TabIndex        =   15
         Top             =   2190
         Width           =   975
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Empresa"
         Height          =   195
         Left            =   360
         TabIndex        =   14
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Inicio"
         Height          =   255
         Left            =   360
         TabIndex        =   13
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Fin"
         Height          =   255
         Left            =   3000
         TabIndex        =   12
         Top             =   1680
         Width           =   495
      End
   End
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   6375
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
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   600
         Width           =   765
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   495
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   18
      Top             =   3840
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMantenimientoExperienciaLaboral.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMantenimientoExperienciaLaboral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL  As String

Public sopcion As String
Public scod_fabrica As String
Public stip_Trabajador As String
Public Codigo As String
Public Sec As Integer







Private Sub dtpFechaFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtMotivoCese.SetFocus
        SelectionText Me.txtMotivoCese
    End If
End Sub

Private Sub dtpFechaInicio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.dtpFechaFin.SetFocus
    End If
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
    
    
    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open

        Con.BeginTrans
''''''''''''''''''''


        strSQL = "EXEC Rh_Actualiza_Experiencia_Laboral '" & _
        sopcion & "','" & _
        scod_fabrica & "','" & _
        stip_Trabajador & "','" & _
        Me.Txt_Codigo_Trabajador & "','" & _
        Sec & "','" & _
        Me.txtEmpresa & "','" & _
        Me.txtCargo & "','" & _
        Me.txtJefeInmediato & "','" & _
        Format(Month(Me.dtpFechaInicio), "00") & "','" & _
        Year(Me.dtpFechaInicio) & "','" & _
        Format(Month(Me.dtpFechaFin), "00") & "','" & _
        Year(Me.dtpFechaFin) & "','" & _
        Me.txtMotivoCese & "'"

        ExecuteCommandSQL cCONNECT, strSQL

        Con.CommitTrans


        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault

    ErrorHandler Err, "Salvar_Datos"
End Sub

Private Sub txtCargo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtJefeInmediato.SetFocus
        SelectionText Me.txtJefeInmediato
    End If
End Sub

Private Sub txtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtCargo.SetFocus
        SelectionText Me.txtCargo
    End If
End Sub

Private Sub txtJefeInmediato_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.dtpFechaInicio.SetFocus
    End If
End Sub

Private Sub txtMotivoCese_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.FunctButt1.SetFocus
    End If
End Sub
