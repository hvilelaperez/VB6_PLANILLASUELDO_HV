VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmAddDepositoCTS 
   Caption         =   "Deposito de CTS"
   ClientHeight    =   3630
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6495
   LinkTopic       =   "Form1"
   ScaleHeight     =   3630
   ScaleWidth      =   6495
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2835
      Left            =   30
      TabIndex        =   6
      Top             =   -45
      Width           =   6405
      Begin VB.TextBox txtTipoCambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Text            =   "0"
         Top             =   1350
         Width           =   810
      End
      Begin MSComCtl2.DTPicker dtpFec_Inicio 
         Height          =   315
         Left            =   1560
         TabIndex        =   0
         Top             =   240
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         Format          =   23986177
         CurrentDate     =   39014
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Text            =   "Detalle del Calculo de CTS - PERIODO"
         Top             =   1830
         Width           =   4605
      End
      Begin MSComCtl2.DTPicker dtpFec_Final 
         Height          =   315
         Left            =   4590
         TabIndex        =   1
         Top             =   240
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         Format          =   23986177
         CurrentDate     =   39014
      End
      Begin MSComCtl2.DTPicker dtpFec_Emision 
         Height          =   315
         Left            =   1560
         TabIndex        =   2
         Top             =   825
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         Format          =   23986177
         CurrentDate     =   39014
      End
      Begin MSComCtl2.DTPicker dtpAnoMesIniPromedios 
         Height          =   315
         Left            =   1560
         TabIndex        =   12
         Top             =   2250
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyyy/MM"
         Format          =   23986179
         CurrentDate     =   39014
      End
      Begin MSComCtl2.DTPicker dtpAnoMesTopePromedios 
         Height          =   315
         Left            =   4590
         TabIndex        =   13
         Top             =   2235
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyyy/MM"
         Format          =   23986179
         CurrentDate     =   39014
      End
      Begin VB.Label Label6 
         Caption         =   "Año/Mes Inicio Promedios + Faltas:"
         Height          =   450
         Left            =   120
         TabIndex        =   15
         Top             =   2220
         Width           =   1395
      End
      Begin VB.Label Label5 
         Caption         =   "Año/Mes Tope Promedios + Faltas:"
         Height          =   375
         Left            =   3195
         TabIndex        =   14
         Top             =   2295
         Width           =   1605
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Cambio:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   1380
         Width           =   1155
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Emisión:"
         Height          =   405
         Left            =   120
         TabIndex        =   10
         Top             =   780
         Width           =   720
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Final:"
         Height          =   195
         Left            =   3195
         TabIndex        =   9
         Top             =   285
         Width           =   870
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Descripción :"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   1830
         Width           =   930
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Inicio :"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   285
         Width           =   960
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2010
      TabIndex        =   5
      Top             =   2985
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~1~0~3~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmAddDepositoCTS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public oParent As Object
Public sAccion As String
Public sCOD_FABRICA     As String
Public sTIPO_PLANILLA   As String
Public sNUM_CORRE_CTS   As Long


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub


Private Sub Grabar()
On Error GoTo errx
Dim sSql As String

If RTrim(txtObservaciones.Text) = "" Then
    Aviso "Ingreso de Observaciones es obligatorio para referenciar periodo de CTS", 2
    Exit Sub
End If

If Val(txtTipoCambio.Text) <= 0 Then
    Aviso "Tipo de Cambio es obligatorio ", 2
    Exit Sub
End If

sSql = "RH_CTS_MAN_CABECERA_CTS '$','$','$','$','$','$','$','$','$','$','$'"
sSql = VBsprintf(sSql, sAccion, sCOD_FABRICA, sTIPO_PLANILLA, sNUM_CORRE_CTS, dtpFec_Inicio.Value, dtpFec_Final.Value, txtObservaciones.Text, dtpFec_Emision.Value, txtTipoCambio.Text, dtpAnoMesIniPromedios.Year & Format(dtpAnoMesIniPromedios.Month, "00"), dtpAnoMesTopePromedios.Year & Format(dtpAnoMesTopePromedios.Month, "00"))

ExecuteSQL cCONNECT, sSql
oParent.Buscar
Unload Me
Exit Sub
errx:
    Aviso Err.Description, 1

End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt1.SetFocus
    End If

End Sub

Private Sub txtTipoCambio_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtObservaciones.SetFocus
    End If
End Sub
