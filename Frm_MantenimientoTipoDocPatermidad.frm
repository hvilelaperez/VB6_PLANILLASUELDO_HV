VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_MantenimientoTipoDocPatermidad 
   Caption         =   "Form1"
   ClientHeight    =   7185
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8085
   LinkTopic       =   "Form1"
   ScaleHeight     =   7185
   ScaleWidth      =   8085
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2595
      TabIndex        =   0
      Top             =   6600
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_MantenimientoTipoDocPatermidad.frx":0000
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
      Left            =   150
      TabIndex        =   1
      Top             =   120
      Width           =   7710
      _ExtentX        =   13600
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
      Column(1)       =   "Frm_MantenimientoTipoDocPatermidad.frx":00A4
      Column(2)       =   "Frm_MantenimientoTipoDocPatermidad.frx":016C
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_MantenimientoTipoDocPatermidad.frx":0210
      FormatStyle(2)  =   "Frm_MantenimientoTipoDocPatermidad.frx":0348
      FormatStyle(3)  =   "Frm_MantenimientoTipoDocPatermidad.frx":03F8
      FormatStyle(4)  =   "Frm_MantenimientoTipoDocPatermidad.frx":04AC
      FormatStyle(5)  =   "Frm_MantenimientoTipoDocPatermidad.frx":0584
      FormatStyle(6)  =   "Frm_MantenimientoTipoDocPatermidad.frx":063C
      ImageCount      =   0
      PrinterProperties=   "Frm_MantenimientoTipoDocPatermidad.frx":071C
   End
End
Attribute VB_Name = "Frm_MantenimientoTipoDocPatermidad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String
Dim Valor As String
Private Sub Form_Load()
mostrar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
    Case "CAMBIAR"
        
          If MsgBox("Esta seguro de cambiar de estado ", vbInformation + vbYesNo, "AVISO") = vbYes Then

                If GridEX1.Value(GridEX1.Columns("FLG_SELECCIONABLE").Index) = "S" Then
                Valor = "N"
                Else
                Valor = "S"
                End If
                
                strSQL = "EXEC HI_MANTE_TipoDocPatermidad  'U','" & GridEX1.Value(GridEX1.Columns("Cod_tipo_Doc_paternidad").Index) & "','" & Valor & "'"
                Call ExecuteSQL(cCONNECT, strSQL)
                mostrar
    
          End If
        
          
    Case "CANCELAR"
       Unload Me
    End Select
End Sub

Sub mostrar()
 strSQL = " EXEC HI_MUESTRA_TipoDocPatermidad "
 Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
 GridEX1.Columns("Cod_tipo_Doc_paternidad").Width = 600
 GridEX1.Columns("Des_tipo_Doc_paternidad").Width = 6000
 
End Sub


