VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frm_AFP_Liquidacion_Anual 
   Caption         =   "Liquidación Anual de Aportes - AFP"
   ClientHeight    =   8295
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12585
   LinkTopic       =   "Form1"
   ScaleHeight     =   8295
   ScaleWidth      =   12585
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   3
      Top             =   -15
      Width           =   12495
      Begin VB.TextBox Txtcod_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1440
         MaxLength       =   3
         TabIndex        =   9
         Top             =   255
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   8
         Top             =   255
         Visible         =   0   'False
         Width           =   3705
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1920
         TabIndex        =   7
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1440
         TabIndex        =   6
         Top             =   600
         Width           =   495
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1440
         TabIndex        =   4
         Top             =   960
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   126484483
         CurrentDate     =   38779
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   11040
         TabIndex        =   5
         Top             =   480
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   600
         Width           =   1125
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   960
         Width           =   285
      End
   End
   Begin VB.Frame Frame2 
      Height          =   6255
      Left            =   0
      TabIndex        =   1
      Top             =   1320
      Width           =   12495
      Begin GridEX20.GridEX GridEX1 
         Height          =   6015
         Left            =   60
         TabIndex        =   2
         Top             =   120
         Width           =   12375
         _ExtentX        =   21828
         _ExtentY        =   10610
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frm_AFP_Liquidacion_Anual.frx":0000
         Column(2)       =   "frm_AFP_Liquidacion_Anual.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frm_AFP_Liquidacion_Anual.frx":016C
         FormatStyle(2)  =   "frm_AFP_Liquidacion_Anual.frx":02A4
         FormatStyle(3)  =   "frm_AFP_Liquidacion_Anual.frx":0354
         FormatStyle(4)  =   "frm_AFP_Liquidacion_Anual.frx":0408
         FormatStyle(5)  =   "frm_AFP_Liquidacion_Anual.frx":04E0
         FormatStyle(6)  =   "frm_AFP_Liquidacion_Anual.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frm_AFP_Liquidacion_Anual.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   9615
      TabIndex        =   0
      Top             =   7665
      Width           =   2760
      _ExtentX        =   4868
      _ExtentY        =   900
      Custom          =   $"frm_AFP_Liquidacion_Anual.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frm_AFP_Liquidacion_Anual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Dim strSQL As String

  


 

Private Sub Form_Load()
DTPicker1 = Now
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
mostrar
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

 
strSQL = "rh_Muestra_Comprobante_Retenciones_AFP_Mensual '" & Format(DTPicker1, "yyyy") & "','" & Txt_Tipo & "','001'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.SetFocus




GridEX1.Columns("Cod_Fabrica").Width = 0
      
GridEX1.Columns("Codigo").Width = 800
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

 GridEX1.Columns("Apellidos").Width = 2000
 GridEX1.Columns("Apellidos").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Nombre").Width = 2000
GridEX1.Columns("Nombre").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("dni").Width = 0
GridEX1.Columns("Tip_Trabajador").Width = 0
GridEX1.Columns("cod_trabajador").Width = 0
  

GridEX1.Columns("ENE").Width = 700
GridEX1.Columns("ENE").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("ENE").Format = "0.00"
GridEX1.Columns("FEB").Width = 700
GridEX1.Columns("FEB").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("FEB").Format = "0.00"
GridEX1.Columns("MAR").Width = 700
GridEX1.Columns("MAR").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("MAR").Format = "0.00"
GridEX1.Columns("ABR").Width = 700
GridEX1.Columns("ABR").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("ABR").Format = "0.00"
GridEX1.Columns("MAY").Width = 700
GridEX1.Columns("MAY").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("MAY").Format = "0.00"
GridEX1.Columns("JUN").Width = 700
GridEX1.Columns("JUN").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("JUN").Format = "0.00"
GridEX1.Columns("JUL").Width = 700
GridEX1.Columns("JUL").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("JUL").Format = "0.00"
GridEX1.Columns("AGO").Width = 700
GridEX1.Columns("AGO").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("AGO").Format = "0.00"
GridEX1.Columns("SEP").Width = 700
GridEX1.Columns("SEP").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("SEP").Format = "0.00"
GridEX1.Columns("OCT").Width = 700
GridEX1.Columns("OCT").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("OCT").Format = "0.00"
GridEX1.Columns("NOV").Width = 700
GridEX1.Columns("NOV").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("NOV").Format = "0.00"
GridEX1.Columns("DIC").Width = 700
GridEX1.Columns("DIC").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("DIC").Format = "0.00"

GridEX1.Columns("TOTAL").Width = 900
GridEX1.Columns("TOTAL").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("TOTAL").Format = "0.00"

GridEX1.Columns("FEC_CESE").Width = 1000
GridEX1.Columns("FEC_CESE").Caption = "FECHA DE CESE"
GridEX1.Columns("FEC_CESE").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("TIP_PLANILLA").Visible = False
GridEX1.Columns("COD_AFP").Visible = False

 
     
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Reporte2
 Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte2()
 
On Error GoTo ErrorImpresion
Dim oo As Object
 
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rh_LiquidacionAnualAFP.XLT"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE2", GridEX1.ADORecordset, GridEX1.ADORecordset, Trim(Format(DTPicker1, "yyyy"))
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub
 


Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        
    End If


End Sub


Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
                    DTPicker1.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub


