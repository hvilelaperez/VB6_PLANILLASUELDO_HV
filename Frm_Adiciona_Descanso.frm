VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Adiciona_Descanso 
   Caption         =   "Descanso Fisico"
   ClientHeight    =   3930
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6330
   LinkTopic       =   "Form1"
   ScaleHeight     =   3930
   ScaleWidth      =   6330
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   4
      Top             =   3360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Adiciona_Descanso.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6255
      Begin VB.TextBox Txt_Observaciones 
         Height          =   1095
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   3
         Top             =   1920
         Width           =   4455
      End
      Begin MSComCtl2.DTPicker DtHasta 
         Height          =   300
         Left            =   3480
         TabIndex        =   2
         Top             =   1320
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   113836033
         CurrentDate     =   38987
      End
      Begin MSComCtl2.DTPicker DtInicio 
         Height          =   300
         Left            =   1440
         TabIndex        =   1
         Top             =   1320
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   113311745
         CurrentDate     =   38987
      End
      Begin VB.Frame Frame2 
         Enabled         =   0   'False
         Height          =   1095
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   6015
         Begin VB.TextBox Txt_Periodo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1320
            TabIndex        =   10
            Top             =   600
            Width           =   735
         End
         Begin VB.TextBox Txt_Trabajador 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2040
            TabIndex        =   8
            Top             =   240
            Width           =   3615
         End
         Begin VB.TextBox Txt_Codigo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1320
            TabIndex        =   6
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Periodo"
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   600
            Width           =   540
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador"
            Height          =   195
            Left            =   120
            TabIndex        =   7
            Top             =   240
            Width           =   765
         End
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Observaciones"
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   1800
         Width           =   1065
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Hasta"
         Height          =   195
         Left            =   2880
         TabIndex        =   12
         Top             =   1320
         Width           =   420
      End
      Begin VB.Label Label2 
         Caption         =   "Desde"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   1320
         Width           =   855
      End
   End
End
Attribute VB_Name = "Frm_Adiciona_Descanso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_fabrica As String
Public stip_trabajador As String
Public Stip_Planilla As String
Public scod_trabajador As String
Public sPeriodo As String
Public Saccion As String
Public Sec As Integer
Public Sec_Periodo As Integer



Private Sub DtHasta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    Txt_Observaciones.SetFocus
End If
End Sub

Private Sub DtInicio_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    DtHasta.SetFocus
End If
End Sub

Private Sub Form_Load()
DtHasta.Value = Date
DtInicio.Value = Date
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
Dim SQL As String
On Error GoTo hand

 SQL = "Rh_Up_Descanso_Fisico_Vacaciones '" & Saccion & "','" & scod_fabrica & "','" & Stip_Planilla & "','" & stip_trabajador & "','" & _
 scod_trabajador & "','" & sPeriodo & "','" & Sec_Periodo & "','" & Sec & "','" & Format(DtInicio, "dd/mm/yyyy") & "','" & Format(DtHasta, "dd/mm/yyyy") & _
 "','" & Txt_Observaciones & "'"

 
Call ExecuteSQL(cCONNECT, SQL)
 
 Unload Me
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Descanso Fisico"
End Sub



