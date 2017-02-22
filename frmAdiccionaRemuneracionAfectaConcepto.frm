VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmAdiccionaRemuneracionAfectaConcepto 
   Caption         =   "Adiciona Reuneracion Afecta Concepto"
   ClientHeight    =   5130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6105
   LinkTopic       =   "Form1"
   ScaleHeight     =   5130
   ScaleWidth      =   6105
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX1 
      Height          =   4215
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5805
      _ExtentX        =   10239
      _ExtentY        =   7435
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmAdiccionaRemuneracionAfectaConcepto.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmAdiccionaRemuneracionAfectaConcepto.frx":0352
      Column(2)       =   "frmAdiccionaRemuneracionAfectaConcepto.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmAdiccionaRemuneracionAfectaConcepto.frx":04BE
      FormatStyle(2)  =   "frmAdiccionaRemuneracionAfectaConcepto.frx":05F6
      FormatStyle(3)  =   "frmAdiccionaRemuneracionAfectaConcepto.frx":06A6
      FormatStyle(4)  =   "frmAdiccionaRemuneracionAfectaConcepto.frx":075A
      FormatStyle(5)  =   "frmAdiccionaRemuneracionAfectaConcepto.frx":0832
      FormatStyle(6)  =   "frmAdiccionaRemuneracionAfectaConcepto.frx":08EA
      FormatStyle(7)  =   "frmAdiccionaRemuneracionAfectaConcepto.frx":09CA
      FormatStyle(8)  =   "frmAdiccionaRemuneracionAfectaConcepto.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmAdiccionaRemuneracionAfectaConcepto.frx":12CE
      PrinterProperties=   "frmAdiccionaRemuneracionAfectaConcepto.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   1
      Top             =   4440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmAdiccionaRemuneracionAfectaConcepto.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmAdiccionaRemuneracionAfectaConcepto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public cod_fabrica As String
Public Tip_Planilla As String
Public Cod_RemAfecta As String
Public Tip_Concepto As String

Dim strSQL As String




Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Salvar_Datos
    Case "CANCELAR"
        Unload Me
End Select
End Sub


Public Sub CargaGrilla()
On Error GoTo Err_Buscar
    
strSQL = "EXEC rh_Muestra_Conceptos_Planilla  '" & Tip_Planilla & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


GridEX1.FrozenColumns = 5
GridEX1.ColumnHeaderHeight = 500

GridEX1.Columns("Tip_planilla").Caption = "Tip. Trabajador"
GridEX1.Columns("Tip_planilla").Width = 500

GridEX1.Columns("Tip_Concepto").Caption = "Tip. Concepto"
GridEX1.Columns("Tip_Concepto").Width = 700


GridEX1.Columns("Cod_Concepto").Caption = "Cod. Concepto"
GridEX1.Columns("Cod_Concepto").Width = 700


GridEX1.Columns("Descripcion").Caption = "Des. Concepto"
GridEX1.Columns("Descripcion").Width = 1500
  
GridEX1.Columns("flg_calculado").Caption = "Flg. Calculado"
GridEX1.Columns("flg_calculado").Width = 400
  
GridEX1.Columns("cod_ctaCont").Caption = "Cod. Cta Ctble"
GridEX1.Columns("cod_ctaCont").Width = 1000
  
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Muestra Remuneracion Afecta Detalle"
End Sub

Sub Salvar_Datos()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
        
    Screen.MousePointer = vbHourglass

        strSQL = "EXEC UP_rh_Remuneraciones_Afectas_Detalle '" & _
        "I" & "','" & _
        cod_fabrica & "','" & _
        Tip_Planilla & "','" & _
        Cod_RemAfecta & "','" & _
        Tip_Concepto & "','" & _
        GridEX1.Value(GridEX1.Columns("Cod_Concepto").Index) & "',0,'" & _
        vusu & "'"


        ExecuteCommandSQL cCONNECT, strSQL

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        oParent.BUSCAR
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub



Private Sub GridEX1_DblClick()
    If GridEX1.RowCount > 0 Then GridEX1.ADORecordset.AbsolutePosition = GridEX1.RowIndex(GridEX1.Row)
    Salvar_Datos
End Sub
