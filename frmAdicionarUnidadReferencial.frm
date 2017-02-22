VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAdicionarUnidadReferencial 
   Caption         =   "Adicionar / Modificar Unidad Referencial"
   ClientHeight    =   2115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4185
   LinkTopic       =   "Form1"
   ScaleHeight     =   2115
   ScaleWidth      =   4185
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Txt_Importe 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   2025
      TabIndex        =   1
      Text            =   "0"
      Top             =   855
      Width           =   1080
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   1005
      TabIndex        =   0
      Top             =   1335
      Width           =   2550
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmAdicionarUnidadReferencial.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "mm-yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   10250
         SubFormatType   =   0
      EndProperty
      Height          =   300
      Left            =   2055
      TabIndex        =   5
      Top             =   105
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "  yyyy"
      Format          =   23986179
      CurrentDate     =   38838
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "mm-yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   10250
         SubFormatType   =   0
      EndProperty
      Height          =   300
      Left            =   2055
      TabIndex        =   6
      Top             =   480
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "MM"
      Format          =   23986179
      CurrentDate     =   38838
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Importe"
      Height          =   195
      Left            =   750
      TabIndex        =   4
      Top             =   855
      Width           =   525
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Mes"
      Height          =   195
      Left            =   750
      TabIndex        =   3
      Top             =   510
      Width           =   300
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Año"
      Height          =   195
      Left            =   750
      TabIndex        =   2
      Top             =   150
      Width           =   285
   End
End
Attribute VB_Name = "frmAdicionarUnidadReferencial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo As String
Public Descripcion As String
Dim strSQL As String
Public scod_unid_referencial As String
Public Saccion As String



Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    DTPicker2.SetFocus
End If
End Sub

Private Sub DTPicker2_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    Txt_Importe.SetFocus
End If
End Sub

Private Sub Form_Load()
DTPicker1.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GRABAR"
        Grabar
    Case "CANCELAR"
        Unload Me

End Select
End Sub

Private Sub Txt_Importe_GotFocus()
SelectionText Txt_Importe
End Sub

Private Sub Txt_Importe_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    FunctButt1.SetFocus
End If
End Sub

Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC rh_guardar_Unidad_Referencial_1 '" & Saccion & "','" & scod_unid_referencial & "','" & DTPicker1.Year & "','" & Format(DTPicker2.Month, "00") & _
"','" & Txt_Importe & "','" & vusu & "','" & ComputerName & "','" & Date & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "Dias Compensados"
End Sub




