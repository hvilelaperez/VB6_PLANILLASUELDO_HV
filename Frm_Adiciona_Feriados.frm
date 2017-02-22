VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Adiciona_Feriados 
   Caption         =   "Mantenimiento de Feriados"
   ClientHeight    =   5895
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6435
   LinkTopic       =   "Form1"
   ScaleHeight     =   5895
   ScaleWidth      =   6435
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   4455
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   6255
      Begin VB.Frame Frame3 
         Height          =   2295
         Left            =   150
         TabIndex        =   7
         Top             =   840
         Visible         =   0   'False
         Width           =   6015
         Begin VB.CommandButton Command1 
            Caption         =   "&Salir"
            Height          =   510
            Left            =   2880
            TabIndex        =   14
            Top             =   1560
            Width           =   1245
         End
         Begin VB.TextBox txtobs 
            Height          =   285
            Left            =   1560
            TabIndex        =   13
            Top             =   1120
            Width           =   4335
         End
         Begin VB.TextBox txthoras 
            Height          =   285
            Left            =   1560
            TabIndex        =   11
            Text            =   "0"
            Top             =   720
            Width           =   1335
         End
         Begin MSComCtl2.DTPicker DTFecha 
            Height          =   300
            Left            =   1560
            TabIndex        =   8
            Top             =   285
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   126812161
            CurrentDate     =   38986
         End
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   510
            Left            =   1560
            TabIndex        =   15
            Top             =   1560
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   900
            Custom          =   "0~0~GRABAR~Verdadero~Verdadero~Grabar~0~0~1~~0~Falso~Falso~Grabar~"
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1200
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.Label Label4 
            Caption         =   "Observación : "
            Height          =   255
            Left            =   240
            TabIndex        =   12
            Top             =   1125
            Width           =   1095
         End
         Begin VB.Label Label3 
            Caption         =   "Horas : "
            Height          =   255
            Left            =   240
            TabIndex        =   10
            Top             =   720
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "Fecha : "
            Height          =   255
            Left            =   240
            TabIndex        =   9
            Top             =   360
            Width           =   735
         End
      End
      Begin GridEX20.GridEX gexCargos 
         Height          =   4065
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   7170
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Adiciona_Feriados.frx":0000
         Column(2)       =   "Frm_Adiciona_Feriados.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Adiciona_Feriados.frx":016C
         FormatStyle(2)  =   "Frm_Adiciona_Feriados.frx":02A4
         FormatStyle(3)  =   "Frm_Adiciona_Feriados.frx":0354
         FormatStyle(4)  =   "Frm_Adiciona_Feriados.frx":0408
         FormatStyle(5)  =   "Frm_Adiciona_Feriados.frx":04E0
         FormatStyle(6)  =   "Frm_Adiciona_Feriados.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Adiciona_Feriados.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1350
      TabIndex        =   2
      Top             =   5280
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"Frm_Adiciona_Feriados.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   6255
      Begin VB.TextBox txtano 
         Height          =   285
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   0
         Top             =   240
         Width           =   975
      End
      Begin FunctionsButtons.FunctButt FBBuscar 
         Height          =   405
         Left            =   4920
         TabIndex        =   4
         Top             =   180
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   714
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   400
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         Caption         =   "Año: "
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   300
         Width           =   495
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   480
      Top             =   5400
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Adiciona_Feriados"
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



Private Sub Command1_Click()
Frame3.Visible = False
End Sub

Private Sub FBBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Call Buscar

End Sub


Sub Buscar()
strSQL = "select * from Rh_Feriados where year(dia)= '" & txtano.Text & "' order by dia"

Set gexCargos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

'gexCargos.Columns("NRO_HORAS").Width = 1000
gexCargos.Columns("observacion").Width = 3300
gexCargos.Columns("dia").Width = 1200

'gexCargos.Columns("NRO_HORAS").Caption = "Horas"
gexCargos.Columns("dia").Caption = "Fecha"
End Sub

Private Sub Form_Load()
txtano.Text = Year(Date)
DtFecha.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
        Frame3.Visible = True
        txthoras.SetFocus
Case "ELIMINAR"
        Call ELIMINAR
Case "SALIR"
    Unload Me
End Select
End Sub

Sub ELIMINAR()
Dim SQL As String
On Error GoTo hand

 SQL = "Rh_Carga_Feriados '" & gexCargos.Value(gexCargos.Columns("Dia").Index) & "','" & gexCargos.Value(gexCargos.Columns("Observacion").Index) & "','" & gexCargos.Value(gexCargos.Columns("NRO_HORAS").Index) & "','D'"
 
Call ExecuteSQL(cCONNECT, SQL)
 MsgBox "Se elimino correctamente el Feriado"
 txtobs.Text = ""
 txthoras.Text = 0
 DtFecha.Value = Date
 Frame3.Visible = False
 Call Buscar
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Feriado"
End Sub

Sub Grabar()
Dim SQL As String
On Error GoTo hand

 SQL = "Rh_Carga_Feriados '" & DtFecha.Value & "','" & Trim(txtobs.Text) & "','" & txthoras.Text & "','I'"
 
Call ExecuteSQL(cCONNECT, SQL)
 MsgBox "Se guardo correctamente el Feriado"
 txtobs.Text = ""
 txthoras.Text = 0
 DtFecha.Value = Date
 Frame3.Visible = False
 Call Buscar
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Feriado"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call Grabar
End Sub

Private Sub txtano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FBBuscar.SetFocus
End If

End Sub

Private Sub txthoras_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtobs.SetFocus
End If

End Sub

Private Sub txtobs_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt2.SetFocus
End If

End Sub
