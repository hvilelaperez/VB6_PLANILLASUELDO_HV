VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmNivelaSueldosbasicos 
   Caption         =   "Nivelar sueldos basicos"
   ClientHeight    =   2010
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6180
   LinkTopic       =   "Form1"
   ScaleHeight     =   2010
   ScaleWidth      =   6180
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   405
      Left            =   3090
      TabIndex        =   8
      Top             =   1470
      Width           =   1395
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   405
      Left            =   1710
      TabIndex        =   7
      Top             =   1470
      Width           =   1395
   End
   Begin VB.TextBox txtValHorComp 
      Height          =   285
      Left            =   2010
      TabIndex        =   6
      Top             =   870
      Width           =   795
   End
   Begin MSComCtl2.DTPicker DTPFecVigencia 
      Height          =   285
      Left            =   2040
      TabIndex        =   0
      Top             =   450
      Width           =   1785
      _ExtentX        =   3149
      _ExtentY        =   503
      _Version        =   393216
      Format          =   97648641
      CurrentDate     =   40779
   End
   Begin VB.TextBox txtDesTipPlanilla 
      Height          =   285
      Left            =   2940
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   90
      Width           =   3045
   End
   Begin VB.TextBox txtCodTipPlanilla 
      Height          =   285
      Left            =   2010
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   90
      Width           =   795
   End
   Begin VB.Label Label3 
      Caption         =   "VALOS X HORA A COMPARAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   150
      TabIndex        =   5
      Top             =   810
      Width           =   1545
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "FECHA VIGENCIA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   150
      TabIndex        =   4
      Top             =   480
      Width           =   1545
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "TIPO PLANILLA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   150
      TabIndex        =   1
      Top             =   120
      Width           =   1380
   End
End
Attribute VB_Name = "frmNivelaSueldosbasicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Sub Cargar(CodPlanilla As String, Planilla As String)
txtCodTipPlanilla.Text = CodPlanilla
txtDesTipPlanilla.Text = Planilla
    
End Sub

Private Sub cmdAceptar_Click()
    Dim strSQL As String
    On Error GoTo Salvar_DatosErr
    If Val(txtValHorComp) < 1 Then
        MsgBox "El valor por hora a compra tiene que se mayor que cero", vbInformation, Me.Caption
        Exit Sub
    End If
    
    
 
    strSQL = "EXEC RH_VALOR_HORA_SUELDO_BASICO_TRABAJADORES '" & txtCodTipPlanilla & "','" & DTPFecVigencia.Value & "'," & txtValHorComp & ",'" & vusu & "','" & ComputerName & "'"
      
    ExecuteCommandSQL cCONNECT, strSQL
    MsgBox "Los sueldos basicos fueron nivelados", vbInformation, Me.Caption
    Exit Sub
Salvar_DatosErr:
    ErrorHandler Err, Me.Caption
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    DTPFecVigencia = Date
    txtValHorComp.Text = Empty
End Sub

Private Sub txtValHorComp_KeyPress(KeyAscii As Integer)
    SoloNumeros txtValHorComp, KeyAscii, True, 4, 2
End Sub
