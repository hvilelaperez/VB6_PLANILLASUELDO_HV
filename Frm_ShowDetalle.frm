VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_ShowDetalle 
   ClientHeight    =   3930
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10965
   LinkTopic       =   "Form1"
   ScaleHeight     =   3930
   ScaleWidth      =   10965
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2310
      Left            =   9720
      TabIndex        =   7
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"Frm_ShowDetalle.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9615
      Begin VB.Frame Fra_Modificar 
         Caption         =   "Modificar Concepto"
         Height          =   1935
         Left            =   2640
         TabIndex        =   8
         Top             =   1440
         Visible         =   0   'False
         Width           =   4335
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   510
            Left            =   1080
            TabIndex        =   5
            Top             =   1200
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_ShowDetalle.frx":0129
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.TextBox Txt_Tipo_Concepto 
            Height          =   300
            Left            =   1440
            TabIndex        =   1
            Top             =   360
            Width           =   495
         End
         Begin VB.TextBox Txt_Des_Tipo 
            Height          =   300
            Left            =   1920
            TabIndex        =   2
            Top             =   360
            Width           =   2175
         End
         Begin VB.TextBox Txt_Concepto 
            Height          =   300
            Left            =   1440
            TabIndex        =   3
            Top             =   720
            Width           =   495
         End
         Begin VB.TextBox Txt_Desconcepto 
            Height          =   300
            Left            =   1920
            TabIndex        =   4
            Top             =   720
            Width           =   2175
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Concepto"
            Height          =   195
            Left            =   120
            TabIndex        =   10
            Top             =   360
            Width           =   1050
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Concepto"
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   720
            Width           =   690
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   3735
         Left            =   0
         TabIndex        =   6
         Top             =   120
         Width           =   9495
         _ExtentX        =   16748
         _ExtentY        =   6588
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
         Column(1)       =   "Frm_ShowDetalle.frx":01B3
         Column(2)       =   "Frm_ShowDetalle.frx":027B
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowDetalle.frx":031F
         FormatStyle(2)  =   "Frm_ShowDetalle.frx":0457
         FormatStyle(3)  =   "Frm_ShowDetalle.frx":0507
         FormatStyle(4)  =   "Frm_ShowDetalle.frx":05BB
         FormatStyle(5)  =   "Frm_ShowDetalle.frx":0693
         FormatStyle(6)  =   "Frm_ShowDetalle.frx":074B
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowDetalle.frx":082B
      End
   End
End
Attribute VB_Name = "Frm_ShowDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sTipo As String
Public snum_corre_Asiento As String
Public snum_corre As String
Public sTip_Concepto As String
Public sCod_Concepto As String
Public sEmpresa As String
Public sreg As Integer
Public Ano As String
Public Mes As String
Public semana As String
Public strSQL As String
Public Codigo As String
Public Descripcion As String
Public sCod_Clase_Planilla As String

Public nomFabrica As String
Public grati  As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
 Case "DETALLE"
If GridEX1.RowCount = 0 Then Exit Sub
If GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) = "E" Then
   snum_corre_Asiento = "0000" & Ano & Mes & "51"
End If
If GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) = "O" Then
  snum_corre_Asiento = "0000" & Ano & Mes & "52"
End If
        
strSQL = "SELECT isnull(count(*),0) FROM  CN_COMMMESANO WHERE NUM_CORRE = '" & snum_corre_Asiento & "'"
               
sreg = Trim(DevuelveCampo(strSQL, cCONNECT))
        
If sreg <> 0 Then
  MsgBox "Ya se Genero El Asiento"
  Exit Sub
End If

    Frm_Concepto_Explo.Caption = RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)) + " " + RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)) + " " + RTrim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)) + " " + "Importe" + Str(GridEX1.Value(GridEX1.Columns("Importe").Index))
    Frm_Concepto_Explo.stipo_trabajador = GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)
    Frm_Concepto_Explo.scod_trabajador = GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index)
    Frm_Concepto_Explo.snum_corre = snum_corre
    Frm_Concepto_Explo.sTip_Concepto = sTip_Concepto
    Frm_Concepto_Explo.sCod_Concepto = sCod_Concepto
    Frm_Concepto_Explo.sEmpresa = sEmpresa
    Frm_Concepto_Explo.sTipo = sTipo
    Frm_Concepto_Explo.mostrar
    Frm_Concepto_Explo.Show 1
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Fra_Modificar.Visible = True
    Txt_Tipo_Concepto.SetFocus
Case "IMPRMIR"
        Reporte
Case "SALIR"
    Unload Me

End Select
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

    'strSQL = "RH_SM_MUESTRA_DETALLE_CONCEPTOS '" & Stipo & "','" & snum_corre & "','" & sTip_Concepto & "','" & sCod_Concepto & "','" & sempresa & "'"
    strSQL = "RH_SM_MUESTRA_DETALLE_CONCEPTOS '" & Ano & "','" & Mes & "','" & semana & "','" & sTipo & "','" & sTip_Concepto & "','" & sCod_Concepto & "','" & sEmpresa & "','" & sCod_Clase_Planilla & "','" & vusu & "'"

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
        

    
    GridEX1.Columns("Cantidad").Width = 600
    GridEX1.Columns("Cantidad").Caption = "Nº"
    GridEX1.Columns("Cantidad").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Centro").Width = 2200
    GridEX1.Columns("Centro").Caption = "Centro Costo"
    GridEX1.Columns("Centro").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cod_CenCost").Width = 0
    GridEX1.Columns("Tip_Trabajador").Width = 0
    GridEX1.Columns("Cod_Trabajador").Width = 0

    
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    Grabar
    mostrar
Case "SALIR"
    Fra_Modificar.Visible = False
End Select

End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Concepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
            
        Else
            Call Me.BUSCA_CONCEPTO(1)
        End If
        
    End If
End Sub

Private Sub Txt_Des_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Des_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTO(3)
        Else
            Call Me.BUSCA_TIPOCONCEPTO(2)
        End If
    End If
End Sub

Private Sub Txt_Desconcepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Desconcepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
        Else
            Call Me.BUSCA_CONCEPTO(2)
        End If
    End If

End Sub

Private Sub Txt_Tipo_Concepto_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo_Concepto.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTO(3)
            
        Else
            Call Me.BUSCA_TIPOCONCEPTO(1)
        End If
        
    End If

End Sub
Public Sub BUSCA_TIPOCONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipos_Concepto_Planilla WHERE Tip_Concepto = '" & Trim(Me.Txt_Tipo_Concepto.Text) & "'"
                    Me.Txt_Des_Tipo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Tipos_Concepto_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_Tipo.Text) & "%' ORDER BY Tip_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción AS 'Descripción' FROM Rh_Tipos_Concepto_Planilla ORDER BY Tip_Concepto"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo_Concepto = Trim(Codigo)
                        Me.Txt_Des_Tipo = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    Txt_Concepto.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub
Public Sub BUSCA_CONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & sTipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' and Cod_Concepto='" & Txt_Concepto & "'"
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & sTipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND  Descripción LIKE '%" & Trim(Me.Txt_Desconcepto.Text) & "%' ORDER BY Cod_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & sTipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' "
                        
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Concepto = Trim(Codigo)
                        Me.Txt_Desconcepto = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
               
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub


Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC RH_Up_Actualiza_Subsidio '" & sTipo & "','" & snum_corre & "','002','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & _
"','" & sTip_Concepto & "','" & sCod_Concepto & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)
Fra_Modificar.Visible = False
          
Exit Sub
hand:
    ErrorHandler err, "Dias Compensados"
End Sub


Sub Reporte()

Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion



    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptDetallePorCentroDeCosto.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, sEmpresa, sTipo, Ano, Mes, nomFabrica, grati, cCONNECT, Me.Caption
    
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
