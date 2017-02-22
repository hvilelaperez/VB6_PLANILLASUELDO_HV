VERSION 5.00
Begin VB.Form FrmModTardanza 
   Caption         =   "Modo  de Calculo de Tardanza"
   ClientHeight    =   1860
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4020
   LinkTopic       =   "Form1"
   ScaleHeight     =   1860
   ScaleWidth      =   4020
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   435
      Left            =   2100
      TabIndex        =   2
      Top             =   1380
      Width           =   1395
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Aceptar"
      Height          =   435
      Left            =   660
      TabIndex        =   1
      Top             =   1380
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Modo de Calculo de Tardanza"
      ForeColor       =   &H80000008&
      Height          =   1185
      Left            =   30
      TabIndex        =   0
      Top             =   90
      Width           =   4005
      Begin VB.TextBox txtImporte 
         Height          =   315
         Left            =   2160
         TabIndex        =   5
         Top             =   750
         Width           =   1125
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Manual"
         Height          =   195
         Index           =   0
         Left            =   360
         TabIndex        =   4
         Top             =   390
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Automatica"
         Height          =   195
         Index           =   1
         Left            =   2130
         TabIndex        =   3
         Top             =   420
         Width           =   1335
      End
      Begin VB.Label lblimporte 
         Caption         =   "Importe:"
         Height          =   285
         Left            =   1470
         TabIndex        =   6
         Top             =   780
         Width           =   615
      End
   End
End
Attribute VB_Name = "FrmModTardanza"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public modo As String
Public modo2 As String

Public codfabrica As String
Public tipoplanilla As String
Public numcorre As Integer
Public estado As String
Public importe As Double
Private sStrSql As String
Private Indice   As Integer
Private Sub cmdAceptar_Click()
  Call CambiaModoCalculotardanza

End Sub
Private Sub cmdCancelar_Click()
Unload Me
End Sub

Private Sub CambiaModoCalculotardanza()
  On Error GoTo Salvar_DatosErr
  
  Dim importe2 As Double
  If Left(estado, 1) = "P" Then
        If Indice = 0 Then
           modo2 = "M"
           importe2 = 0
        Else
           modo2 = "A"
           importe2 = Me.txtImporte.Text
        End If
        
        strSQL = "EXEC rh_planilla_mensual_cabecera_cambia_CalTardanzas '" & codfabrica & _
                                                                     "','" & tipoplanilla & _
                                                                      "'," & numcorre & _
                                                                      ",'" & modo2 & _
                                                                     "','" & importe2 & "'"
        ExecuteCommandSQL cCONNECT, strSQL
        Screen.MousePointer = vbDefault
        MsgBox "Se cambio el modo de calculo de la planilla.", vbInformation, "Mensaje"
        Unload Me
   End If
   Exit Sub
   
Salvar_DatosErr:
   Screen.MousePointer = vbDefault
   ErrorHandler Err, "Salvar_Datos"
End Sub

Private Sub Form_Load()

Indice = 0
If modo = "M" Then
  Option1.Item(0).Value = True
  Me.txtImporte.Visible = False
  Me.lblimporte.Visible = False
Else
 Option1.Item(1).Value = True
   Me.txtImporte.Visible = True
   Me.lblimporte.Visible = True
   Me.txtImporte.Text = importe
End If

End Sub

Private Sub Option1_Click(Index As Integer)
 Indice = Index
 
 If Indice = 0 Then
  Me.txtImporte.Visible = False
  Me.lblimporte.Visible = False
  txtImporte.Text = 0
Else
   Me.txtImporte.Visible = True
   Me.lblimporte.Visible = True
   txtImporte.Text = importe
End If
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
Call SoloNumeros(txtImporte, KeyAscii, True, 3)
End Sub
