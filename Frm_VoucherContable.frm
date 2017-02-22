VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Voucher_Contable 
   Caption         =   "Voucher Cotable"
   ClientHeight    =   6765
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8775
   LinkTopic       =   "Form1"
   ScaleHeight     =   6765
   ScaleWidth      =   8775
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3360
      TabIndex        =   2
      Top             =   6240
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_VoucherContable.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8775
      Begin GridEX20.GridEX GridEX1 
         Height          =   5895
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   10398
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
         Column(1)       =   "Frm_VoucherContable.frx":0090
         Column(2)       =   "Frm_VoucherContable.frx":0158
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_VoucherContable.frx":01FC
         FormatStyle(2)  =   "Frm_VoucherContable.frx":0334
         FormatStyle(3)  =   "Frm_VoucherContable.frx":03E4
         FormatStyle(4)  =   "Frm_VoucherContable.frx":0498
         FormatStyle(5)  =   "Frm_VoucherContable.frx":0570
         FormatStyle(6)  =   "Frm_VoucherContable.frx":0628
         ImageCount      =   0
         PrinterProperties=   "Frm_VoucherContable.frx":0708
      End
   End
End
Attribute VB_Name = "Frm_Voucher_Contable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sTipo As String
Public snum_corre As String
Public Ano  As String
Public Mes As String
Public sempresa As String
Public grati  As String
Public cod_clase_planilla As String
Public sClase As String
Public sConcepto As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Reporte_Excel
Case "SALIR"
    Unload Me

End Select
End Sub
Sub Voucher_Contable()
Dim strSQL As String
On Error GoTo Fin
If sClase = "E" Then
    strSQL = "RH_GENERA_VOUCHER_CONTABLE_APORTES_PATRONALES_SCRT_VIDA_LEY '" & Ano & "','" & Mes & "','N','" & vusu & "','" & sConcepto & "'"
Else
    strSQL = "RH_GENERA_VOUCHER_CONTABLE '" & Ano & "','" & Mes & "','" & sTipo & "','N','" & vusu & "','" & sempresa & "','" & grati & "','" & cod_clase_planilla & "'"
End If

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
      
    GridEX1.Columns("COD_CTACONT").Width = 1000
    GridEX1.Columns("COD_CTACONT").Caption = "Cuenta Contable"
    GridEX1.Columns("COD_CTACONT").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Descripcion").Width = 4000
    GridEX1.Columns("Descripcion").Caption = "Descripcion"
    GridEX1.Columns("Descripcion").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("DH").Width = 1500
    GridEX1.Columns("DH").Caption = "Tipo Cuenta"
    GridEX1.Columns("DH").HeaderAlignment = jgexAlignCenter
    
    'GridEX1.Columns("Debe").Width = 1500
    'GridEX1.Columns("Debe").Caption = "DEBE"
    'GridEX1.Columns("Debe").HeaderAlignment = jgexAlignCenter
    
    
    'GridEX1.Columns("HABER").Width = 1500
    'GridEX1.Columns("HABER").Caption = "HABER"
    'GridEX1.Columns("HABER").HeaderAlignment = jgexAlignCenter
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte_Excel()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim Dtipo As String
    Dim sRuta_Logo As String
    
    sRuta_Logo = DevuelveCampo("SELECT RUTA_LOGO = ISNULL(RUTA_LOGO,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
       
    If sClase = "E" Then
        oo.Workbooks.Open vRuta & "\TI_VOUCHER_CONTABLE_VIDA_LEY.XLT"
    Else
        oo.Workbooks.Open vRuta & "\TI_VOUCHER_CONTABLE.XLT"
    End If
    
    If sTipo = "E" Then
        Dtipo = "EMPLEADOS"
    Else
        Dtipo = "OBREROS"
    End If
    
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, Ano, Mes, Dtipo, cCONNECT, sRuta_Logo
    Screen.MousePointer = vbNormal
    oo.Visible = True
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Consulta de Mov. Tela Cruda " & Err.Description, vbCritical, "Impresion"
End Sub



