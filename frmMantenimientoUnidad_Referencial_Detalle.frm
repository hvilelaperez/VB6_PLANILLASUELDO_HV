VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmMantenimientoUnidad_Referencial_Detalle 
   Caption         =   "Detalle Unidad Referencial"
   ClientHeight    =   3945
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7230
   LinkTopic       =   "Form1"
   ScaleHeight     =   3945
   ScaleWidth      =   7230
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   120
      TabIndex        =   1
      Top             =   45
      Width           =   5520
      Begin GridEX20.GridEX GridEX1 
         Height          =   3255
         Left            =   180
         TabIndex        =   2
         Top             =   210
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   5741
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmMantenimientoUnidad_Referencial_Detalle.frx":0000
         Column(2)       =   "frmMantenimientoUnidad_Referencial_Detalle.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":016C
         FormatStyle(2)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":02A4
         FormatStyle(3)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":0354
         FormatStyle(4)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":0408
         FormatStyle(5)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":04E0
         FormatStyle(6)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmMantenimientoUnidad_Referencial_Detalle.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2310
      Left            =   5730
      TabIndex        =   0
      Top             =   210
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"frmMantenimientoUnidad_Referencial_Detalle.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMantenimientoUnidad_Referencial_Detalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_unid_referencial    As String
Dim strSQL As String
Public Saccion As String



Private Sub Form_Load()

Dim sSeguridad  As String
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        frmAdicionarUnidadReferencial.scod_unid_referencial = scod_unid_referencial
        frmAdicionarUnidadReferencial.Saccion = "I"
        frmAdicionarUnidadReferencial.Show 1
        mostrar
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        frmAdicionarUnidadReferencial.Saccion = "D"

        ELIMINAR
        mostrar
        
    Case "MODIFICAR"
        frmAdicionarUnidadReferencial.scod_unid_referencial = scod_unid_referencial
        frmAdicionarUnidadReferencial.Saccion = "U"
        frmAdicionarUnidadReferencial.DTPicker1.Year = GridEX1.Value(GridEX1.Columns("Ano").Index)
        frmAdicionarUnidadReferencial.DTPicker2.Month = GridEX1.Value(GridEX1.Columns("Mes").Index)
        frmAdicionarUnidadReferencial.Txt_Importe.Text = GridEX1.Value(GridEX1.Columns("Importe").Index)
        frmAdicionarUnidadReferencial.Show 1
        mostrar
        
    Case "SALIR"
        Unload Me

End Select
End Sub
Public Sub mostrar()
On Error GoTo Fin

   strSQL = "MUESTRA_DETALLE_UNIDAD_REFERENCIAL '" & scod_unid_referencial & "'"

   Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
   GridEX1.Columns("Ano").Width = 800
   GridEX1.Columns("Ano").Caption = "Año"
   GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Mes").Width = 800
   GridEX1.Columns("Mes").Caption = "Mes"
   GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Importe").Width = 800
   GridEX1.Columns("Importe").Caption = "Importe"
   GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter
   
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub ELIMINAR()
'Dim sql As String
On Error GoTo hand
   
   Saccion = "D"
   sTit = "Eliminar Esta Unidad Referencial"
   
    
   If MsgBox("Desea Eliminar Unidad Referencial...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
   strSQL = "EXEC ELIMINAR_UNIDAD_REFERENCIAL '" & Saccion & "','" & scod_unid_referencial & "','" & Left(GridEX1.Value(GridEX1.Columns("Ano").Index), 4) & "','" & Left(GridEX1.Value(GridEX1.Columns("Mes").Index), 2) & "','" & GridEX1.Value(GridEX1.Columns("Importe").Index) & "','" & vusu & "','" & ComputerName & "','" & Date & "'"

   Call ExecuteSQL(cCONNECT, strSQL)
   
Exit Sub
hand:
    
    ErrorHandler Err, "UNIDAD REFERENCIAL DETALLE "
End Sub


