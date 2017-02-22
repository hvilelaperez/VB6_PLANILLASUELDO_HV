VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Utilidades_Cotton 
   Caption         =   "Utilidades De Cotton Bel"
   ClientHeight    =   8025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11535
   LinkTopic       =   "Form1"
   ScaleHeight     =   8025
   ScaleWidth      =   11535
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   735
      Left            =   120
      TabIndex        =   3
      Top             =   0
      Width           =   11295
      Begin VB.CommandButton Command1 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   9960
         TabIndex        =   6
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Empleados"
         Height          =   255
         Left            =   2040
         TabIndex        =   5
         Top             =   240
         Width           =   2055
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Obreros"
         Height          =   255
         Left            =   480
         TabIndex        =   4
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   9000
      TabIndex        =   2
      Top             =   7560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Utilidades_Cotton.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   6735
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   11535
      Begin GridEX20.GridEX GridEX1 
         Height          =   6495
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   11456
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
         Column(1)       =   "Frm_Utilidades_Cotton.frx":0090
         Column(2)       =   "Frm_Utilidades_Cotton.frx":0158
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Utilidades_Cotton.frx":01FC
         FormatStyle(2)  =   "Frm_Utilidades_Cotton.frx":0334
         FormatStyle(3)  =   "Frm_Utilidades_Cotton.frx":03E4
         FormatStyle(4)  =   "Frm_Utilidades_Cotton.frx":0498
         FormatStyle(5)  =   "Frm_Utilidades_Cotton.frx":0570
         FormatStyle(6)  =   "Frm_Utilidades_Cotton.frx":0628
         ImageCount      =   0
         PrinterProperties=   "Frm_Utilidades_Cotton.frx":0708
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1080
      Top             =   6960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Utilidades_Cotton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public svalor As String

Private Sub Command1_Click()
mostrar
End Sub

Private Sub Form_Load()

svalor = "O"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
If GridEX1.RowCount = 0 Then Exit Sub
  Reporte
Case "SALIR"
    Unload Me

End Select
End Sub
Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

 
strSQL = "Rh_Ct_Utilidades '" & svalor & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_Fabrica").Width = 0
      
GridEX1.Columns("Codigo").Width = 800
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Dias_l").Width = 800
GridEX1.Columns("Dias_l").Caption = "Dias Trab"
GridEX1.Columns("Dias_l").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Rem_Trab").Width = 1000
GridEX1.Columns("Rem_Trab").Caption = "Remuneracion"
GridEX1.Columns("Rem_Trab").HeaderAlignment = jgexAlignCenter



    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim estado As String

    Set oo = CreateObject("excel.application")
   
    oo.Workbooks.Open App.Path & "\Rh_Voucher_Utilidades.XLT"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", svalor, GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index), Left(GridEX1.Value(GridEX1.Columns("codigo").Index), 1), Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub Option1_Click()
svalor = "O"
End Sub

Private Sub Option2_Click()
svalor = "E"
End Sub
