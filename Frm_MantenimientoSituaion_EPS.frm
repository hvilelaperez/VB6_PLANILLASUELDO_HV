VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_MantenimientoSituaion_EPS 
   Caption         =   "Manteniento Situaion EPS"
   ClientHeight    =   7290
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7485
   LinkTopic       =   "Form1"
   ScaleHeight     =   7290
   ScaleWidth      =   7485
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2160
      TabIndex        =   0
      Top             =   6570
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_MantenimientoSituaion_EPS.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6375
      Left            =   75
      TabIndex        =   1
      Top             =   90
      Width           =   7230
      _ExtentX        =   12753
      _ExtentY        =   11245
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_MantenimientoSituaion_EPS.frx":0090
      Column(2)       =   "Frm_MantenimientoSituaion_EPS.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_MantenimientoSituaion_EPS.frx":01FC
      FormatStyle(2)  =   "Frm_MantenimientoSituaion_EPS.frx":0334
      FormatStyle(3)  =   "Frm_MantenimientoSituaion_EPS.frx":03E4
      FormatStyle(4)  =   "Frm_MantenimientoSituaion_EPS.frx":0498
      FormatStyle(5)  =   "Frm_MantenimientoSituaion_EPS.frx":0570
      FormatStyle(6)  =   "Frm_MantenimientoSituaion_EPS.frx":0628
      ImageCount      =   0
      PrinterProperties=   "Frm_MantenimientoSituaion_EPS.frx":0708
   End
End
Attribute VB_Name = "Frm_MantenimientoSituaion_EPS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim strSQL As String
Dim valor As String
Private Sub Form_Load()
mostrar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
    Case "CAMBIAR"
        
          If MsgBox("Esta seguro de cambiar de estado ", vbInformation + vbYesNo, "AVISO") = vbYes Then

                If GridEX1.Value(GridEX1.Columns("FLG_SELECCIONABLE").Index) = "S" Then
                valor = "N"
                Else
                valor = "S"
                End If
                
                strSQL = "EXEC HI_MANTE_Situaion_EPS  'U','" & GridEX1.Value(GridEX1.Columns("Cod_Situacion_EPS").Index) & "','" & valor & "'"
                Call ExecuteSQL(cCONNECT, strSQL)
                mostrar
    
          End If
        
          
    Case "CANCELAR"
       Unload Me
    End Select
End Sub

Sub mostrar()
 strSQL = " EXEC HI_MUESTRA_Situaion_EPS  "
 Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
 GridEX1.Columns("Cod_Situacion_EPS").Width = 600
 GridEX1.Columns("Des_Situacion_EPS").Width = 6000
 
End Sub


