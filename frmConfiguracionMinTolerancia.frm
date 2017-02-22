VERSION 5.00
Begin VB.Form frmConfiguracionMinTolerancia 
   Caption         =   "Configuracion de minutos de tolerancia"
   ClientHeight    =   1140
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5910
   LinkTopic       =   "Form1"
   ScaleHeight     =   1140
   ScaleWidth      =   5910
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdActualizar 
      Caption         =   "&Actualizar"
      Height          =   465
      Left            =   4350
      TabIndex        =   4
      Top             =   300
      Width           =   1425
   End
   Begin VB.TextBox txtNewMinTolerancia 
      Height          =   285
      Left            =   3480
      MaxLength       =   3
      TabIndex        =   0
      Top             =   600
      Width           =   705
   End
   Begin VB.TextBox txtMinTolerancia 
      Height          =   285
      Left            =   3480
      Locked          =   -1  'True
      MaxLength       =   3
      TabIndex        =   2
      Top             =   150
      Width           =   705
   End
   Begin VB.Label Label2 
      Caption         =   "NUEVO MINUTOS DE TOLERANCIA ACTUAL"
      Height          =   375
      Left            =   150
      TabIndex        =   3
      Top             =   570
      Width           =   3255
   End
   Begin VB.Label Label1 
      Caption         =   "MINUTOS DE TOLERANCIA ACTUAL"
      Height          =   285
      Left            =   150
      TabIndex        =   1
      Top             =   180
      Width           =   3255
   End
End
Attribute VB_Name = "frmConfiguracionMinTolerancia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdActualizar_Click()
    If Val(txtNewMinTolerancia) <= 0 Then
        MsgBox "Los minutos de tolerancia tienen que ser mayor que cero...", vbInformation, Me.Caption
        txtNewMinTolerancia.SetFocus
        Exit Sub
    End If
    If MsgBox("Seguro que desea cambiar los minutos de tolerancia...", vbQuestion + vbYesNo, Me.Caption) = vbYes Then
        ExecuteSQL cCONNECT, "update rh_control set MIN_TOLERANCIA_TARDANZA=" & Trim(txtNewMinTolerancia) & ""
        If MsgBox("Desea actalizar los minutos de tolerancia a todos los trabajadores...", vbQuestion + vbYesNo, Me.Caption) = vbYes Then
            ExecuteSQL cCONNECT, "update TG_Operario_Tolerancia_Tardanza set minTardanza=" & Trim(txtNewMinTolerancia) & " where minTardanza <= " & Trim(txtNewMinTolerancia) & ""
        End If
        Unload Me
    End If
    
End Sub

Private Sub Form_Load()
    txtMinTolerancia = DevuelveCampo("select MIN_TOLERANCIA_TARDANZA from rh_control", cCONNECT)
End Sub

Private Sub txtNewMinTolerancia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdActualizar.SetFocus
    Else
        SoloNumeros txtNewMinTolerancia, KeyAscii, False, 0, 2
    End If
End Sub
