VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Modificar_FPago 
   Caption         =   "Modificar Fecha de Pago"
   ClientHeight    =   1575
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3345
   LinkTopic       =   "Form1"
   ScaleHeight     =   1575
   ScaleWidth      =   3345
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   435
      TabIndex        =   2
      Top             =   960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Modificar_FPago.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3255
      Begin MSComCtl2.DTPicker DtInicio 
         Height          =   300
         Left            =   1680
         TabIndex        =   1
         Top             =   300
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   58785793
         CurrentDate     =   38987
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Pago : "
         Height          =   375
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   1335
      End
   End
End
Attribute VB_Name = "Frm_Modificar_FPago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Scod_Fabrica As String
Public Stip_Trabajador As String
Public Stip_Planilla As String
Public Scod_Trabajador As String
Public Speriodo As String
Public Saccion As String
Public Sec As Integer

Private Sub DtHasta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    Txt_Observaciones.SetFocus
End If
End Sub

Private Sub DtInicio_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    FunctButt1.SetFocus
End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Grabar
Case "SALIR"
    Unload Me
End Select
End Sub



Private Sub Txt_Observaciones_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    FunctButt1.SetFocus
End If
End Sub

Sub Grabar()
Dim sql As String
On Error GoTo hand

 sql = "Rh_Modifica_Fecha_Pago '" & Speriodo & "','" & Scod_Fabrica & "','" & Stip_Trabajador & "','" & Scod_Trabajador & "','" & Format(DtInicio, "dd/mm/yyyy") & "'"
 
Call ExecuteSQL(cCONNECT, sql)
 
 Unload Me
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Descanso Fisico"
End Sub



