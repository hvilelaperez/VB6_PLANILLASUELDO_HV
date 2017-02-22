VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmRegistroBonoLibreMensual 
   Caption         =   "Registro de Bono Libre - Mensual"
   ClientHeight    =   3780
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7110
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   7110
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   120
      TabIndex        =   0
      Top             =   45
      Width           =   5520
      Begin GridEX20.GridEX GridEX1 
         Height          =   3255
         Left            =   180
         TabIndex        =   1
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
         Column(1)       =   "FrmRegistroBonoLibreMensual.frx":0000
         Column(2)       =   "FrmRegistroBonoLibreMensual.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmRegistroBonoLibreMensual.frx":016C
         FormatStyle(2)  =   "FrmRegistroBonoLibreMensual.frx":02A4
         FormatStyle(3)  =   "FrmRegistroBonoLibreMensual.frx":0354
         FormatStyle(4)  =   "FrmRegistroBonoLibreMensual.frx":0408
         FormatStyle(5)  =   "FrmRegistroBonoLibreMensual.frx":04E0
         FormatStyle(6)  =   "FrmRegistroBonoLibreMensual.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmRegistroBonoLibreMensual.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2310
      Left            =   5730
      TabIndex        =   2
      Top             =   240
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"FrmRegistroBonoLibreMensual.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmRegistroBonoLibreMensual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_unid_referencial    As String
Dim strSQL As String
Public Saccion As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        FrmRegistroBonoLibreMensualAdd.Saccion = "I"
        FrmRegistroBonoLibreMensualAdd.DTPicker1.Value = Date
        FrmRegistroBonoLibreMensualAdd.DTPicker2.Value = Date
        FrmRegistroBonoLibreMensualAdd.Show 1
        mostrar
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        ELIMINAR
        mostrar
        
    Case "MODIFICAR"
        strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & "' And cod_Fabrica ='001'"
            
        FrmRegistroBonoLibreMensualAdd.Saccion = "U"
        FrmRegistroBonoLibreMensualAdd.DTPicker1.Year = GridEX1.Value(GridEX1.Columns("Ano").Index)
        FrmRegistroBonoLibreMensualAdd.DTPicker2.Month = GridEX1.Value(GridEX1.Columns("Mes").Index)
        FrmRegistroBonoLibreMensualAdd.Txt_Tipo.Text = GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index)
        FrmRegistroBonoLibreMensualAdd.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        FrmRegistroBonoLibreMensualAdd.Txt_Importe.Text = GridEX1.Value(GridEX1.Columns("Bono").Index)
        
        FrmRegistroBonoLibreMensualAdd.DTPicker1.Enabled = False
        FrmRegistroBonoLibreMensualAdd.DTPicker2.Enabled = False
        FrmRegistroBonoLibreMensualAdd.Txt_Tipo.Enabled = False
        FrmRegistroBonoLibreMensualAdd.Txt_Planilla.Enabled = False
        FrmRegistroBonoLibreMensualAdd.Show 1
        mostrar
        
    Case "SALIR"
        Unload Me

End Select
End Sub
Public Sub mostrar()
On Error GoTo Fin

   strSQL = "EXEC RH_MUESTRA_DETALLE_BONO_LIBRE_MENSUAL"

   Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
   GridEX1.Columns("Ano").Width = 800
   GridEX1.Columns("Ano").Caption = "Año"
   GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Ano").TextAlignment = jgexAlignCenter
   
   GridEX1.Columns("Mes").Width = 800
   GridEX1.Columns("Mes").Caption = "Mes"
   GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Mes").TextAlignment = jgexAlignCenter
   
   GridEX1.Columns("Tip_Planilla").Width = 1000
   GridEX1.Columns("Tip_Planilla").Caption = "Tipo Planilla"
   GridEX1.Columns("Tip_Planilla").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Tip_Planilla").TextAlignment = jgexAlignCenter
   
   GridEX1.Columns("Bono").Width = 1200
   GridEX1.Columns("Bono").Caption = "Imp.Bono"
   GridEX1.Columns("Bono").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Bono").Format = "#,##0.00"

   GridEX1.Columns("usuario_creacion").Width = 1200
   GridEX1.Columns("usuario_creacion").Caption = "Creac. Usuario"
   GridEX1.Columns("usuario_creacion").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("usuario_creacion").TextAlignment = jgexAlignCenter
   
   GridEX1.Columns("fecha_creacion").Width = 1200
   GridEX1.Columns("fecha_creacion").Caption = "Creac. Fecha"
   GridEX1.Columns("fecha_creacion").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("fecha_creacion").TextAlignment = jgexAlignCenter

Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub ELIMINAR()
'Dim sql As String
On Error GoTo hand
   
   Saccion = "D"
   sTit = "Eliminar Esta Unidad Referencial"
   
    
   If MsgBox("Desea Eliminar el Bono Mensual...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
   strSQL = "EXEC RH_GUARDAR_BONO_LIBRE_MENSUAL '" & Saccion & "','" & Left(GridEX1.Value(GridEX1.Columns("Ano").Index), 4) & "','" & Left(GridEX1.Value(GridEX1.Columns("Mes").Index), 2) & "','" & GridEX1.Value(GridEX1.Columns("tip_planilla").Index) & "'," & GridEX1.Value(GridEX1.Columns("bono").Index) & ",'" & vusu & "'"

   Call ExecuteSQL(cCONNECT, strSQL)
   
Exit Sub
hand:
    
    ErrorHandler err, "UNIDAD REFERENCIAL DETALLE "
End Sub



