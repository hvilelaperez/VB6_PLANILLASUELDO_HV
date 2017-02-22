VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Concepto_Explo 
   ClientHeight    =   3555
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9990
   LinkTopic       =   "Form1"
   ScaleHeight     =   3555
   ScaleWidth      =   9990
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1710
      Left            =   8760
      TabIndex        =   2
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   3016
      Custom          =   $"Frm_Concepto_Explo.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8775
      Begin GridEX20.GridEX GridEX1 
         Height          =   3255
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   5741
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Concepto_Explo.frx":00D6
         Column(2)       =   "Frm_Concepto_Explo.frx":019E
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Concepto_Explo.frx":0242
         FormatStyle(2)  =   "Frm_Concepto_Explo.frx":037A
         FormatStyle(3)  =   "Frm_Concepto_Explo.frx":042A
         FormatStyle(4)  =   "Frm_Concepto_Explo.frx":04DE
         FormatStyle(5)  =   "Frm_Concepto_Explo.frx":05B6
         FormatStyle(6)  =   "Frm_Concepto_Explo.frx":066E
         ImageCount      =   0
         PrinterProperties=   "Frm_Concepto_Explo.frx":074E
      End
   End
End
Attribute VB_Name = "Frm_Concepto_Explo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sTipo As String
Public snum_corre As String
Public sTip_Concepto As String
Public sCod_Concepto As String
Public sEmpresa As String
Public stipo_trabajador, scod_trabajador As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Frm_Adicionar.sTipo = sTipo
    Frm_Adicionar.Caption = Frm_Concepto_Explo.Caption
    Frm_Adicionar.stipo_trabajador = stipo_trabajador
    Frm_Adicionar.scod_trabajador = scod_trabajador
    Frm_Adicionar.snum_corre = snum_corre
    Frm_Adicionar.sTip_Concepto = sTip_Concepto
    Frm_Adicionar.sCod_Concepto = sCod_Concepto
    Frm_Adicionar.saccion = "I"
    
    Frm_Adicionar.Show 1
    mostrar
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Adicionar.saccion = "U"
Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    ELIMINAR
    mostrar
Case "SALIR"
    Unload Me

End Select
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

    strSQL = "RH_SM_MUESTRA_DETALLE_CONCEPTOS_EXPLOSIONADOS '" & sTipo & "','" & snum_corre & "','" & sEmpresa & "','" & stipo_trabajador & "','" & scod_trabajador & "','" & sTip_Concepto & _
    "','" & sCod_Concepto & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("Cod_Fabrica").Width = 0
    
    
    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Paterno").Width = 1500
    GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Apellido_Materno").Width = 1500
    GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Nombre_Trabajador").Width = 1700
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Importe").Width = 800
    GridEX1.Columns("Importe").Caption = "Importe"
    GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter
        

    
    
    GridEX1.Columns("Tip_Trabajador").Width = 0
    GridEX1.Columns("Cod_Trabajador").Width = 0

    
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub ELIMINAR()
Dim SQL As String
On Error GoTo hand
    
    saccion = "D"
   sTit = "Eliminar Este Concepto del Trabajador"
    
   If MsgBox("Desea Eliminar Concepto Trabajador...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
 
    SQL = "Rh_Ingresa_Conceptos_Explo 'D','" & sTipo & "','" & snum_corre & "','002','" & _
     stipo_trabajador & "','" & scod_trabajador & "','" & sTip_Concepto & "','" & sCod_Concepto & _
        "','" & Left(GridEX1.Value(GridEX1.Columns("CONCEPTO").Index), 1) & "','" & Mid(GridEX1.Value(GridEX1.Columns("CONCEPTO").Index), 2, 3) & "',0,''"

        
        Call ExecuteSQL(cCONNECT, SQL)
   
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "ASIGNAR_MAQUINA"
End Sub



