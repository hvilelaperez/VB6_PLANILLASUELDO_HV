VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Adicionar_Utilidad 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Adicionar"
   ClientHeight    =   1470
   ClientLeft      =   -15
   ClientTop       =   270
   ClientWidth     =   4230
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1470
   ScaleWidth      =   4230
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1065
      Left            =   30
      TabIndex        =   3
      Top             =   -60
      Width           =   4170
      Begin VB.TextBox txtano 
         Height          =   300
         Left            =   2625
         TabIndex        =   0
         Top             =   270
         Width           =   1425
      End
      Begin VB.TextBox txtnumero 
         Height          =   300
         Left            =   2385
         TabIndex        =   1
         Text            =   "365"
         Top             =   1920
         Visible         =   0   'False
         Width           =   1380
      End
      Begin VB.TextBox txtimporte 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   2625
         TabIndex        =   2
         Text            =   "0"
         Top             =   600
         Width           =   1425
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "IMPORTE DE UTILIDAD EN S/."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   6
         Top             =   675
         Width           =   2265
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Número de Dias Efectivos : "
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   1920
         Visible         =   0   'False
         Width           =   1980
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "AÑO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   255
         TabIndex        =   4
         Top             =   390
         Width           =   345
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   450
      Left            =   1830
      TabIndex        =   7
      Top             =   990
      Width           =   2370
      _ExtentX        =   4180
      _ExtentY        =   794
      Custom          =   $"Frm_Adicionar_Utilidad.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   420
      ControlSeparator=   10
   End
End
Attribute VB_Name = "Frm_Adicionar_Utilidad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Public Codigo As String
'Public Descripcion As String

'Public sTipo As String
Public sAccion As String
'Public sNum_corre As String
'Public sTipo_Trabajador As String
'Public sCod_Trabajador As String
'Public sTip_Concepto As String
'Public sCod_Concepto As String
Public scod_Fabrica As String

Private strSQL As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            Call Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Sub Grabar()
    On Error GoTo Hand
 
    strSQL = "EXEC RH_AGREGAR_UTILIDADES  '" & sAccion & _
                                       "','" & Trim(scod_Fabrica) & _
                                       "','" & Trim(txtano.Text) & _
                                       "', " & Trim(txtimporte.Text) & _
                                        ",'" & vusu & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    Unload Me
    Exit Sub
Hand:
    SALVAR_CABECERA = False
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Private Sub txtano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    txtimporte.SetFocus
End If
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    FunctButt1.SetFocus
End If
End Sub
