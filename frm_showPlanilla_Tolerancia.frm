VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frm_showPlanillaTolerancia 
   Caption         =   "Minutos de Tolerancia"
   ClientHeight    =   6315
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10635
   LinkTopic       =   "Form1"
   ScaleHeight     =   6315
   ScaleWidth      =   10635
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCambiar 
      Caption         =   "&Cambiar"
      Height          =   405
      Left            =   2970
      TabIndex        =   18
      Top             =   5850
      Width           =   1305
   End
   Begin VB.TextBox txtNewMinTolerancia 
      Height          =   285
      Left            =   2130
      MaxLength       =   3
      TabIndex        =   17
      Top             =   5880
      Width           =   705
   End
   Begin VB.CommandButton cmdMinutosTolerancia 
      Caption         =   "..."
      Height          =   255
      Left            =   9300
      TabIndex        =   15
      ToolTipText     =   "Cambiar minutos de tolerancia"
      Top             =   30
      Width           =   255
   End
   Begin VB.TextBox txtMinTolerancia 
      Height          =   285
      Left            =   8535
      Locked          =   -1  'True
      MaxLength       =   3
      TabIndex        =   13
      Top             =   0
      Width           =   705
   End
   Begin VB.TextBox TxtNom_Trabajador 
      Height          =   315
      Left            =   3480
      TabIndex        =   12
      Top             =   615
      Width           =   3135
   End
   Begin VB.TextBox TxtCod_Trabajador 
      Height          =   315
      Left            =   2640
      MaxLength       =   4
      TabIndex        =   11
      Top             =   615
      Width           =   840
   End
   Begin VB.TextBox TxtTip_Trabajador 
      Height          =   315
      Left            =   2160
      MaxLength       =   1
      TabIndex        =   10
      Top             =   615
      Width           =   480
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4755
      Left            =   0
      TabIndex        =   9
      Top             =   1020
      Width           =   10575
      _ExtentX        =   18653
      _ExtentY        =   8387
      Version         =   "2.0"
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frm_showPlanilla_Tolerancia.frx":0000
      Column(2)       =   "frm_showPlanilla_Tolerancia.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frm_showPlanilla_Tolerancia.frx":016C
      FormatStyle(2)  =   "frm_showPlanilla_Tolerancia.frx":02A4
      FormatStyle(3)  =   "frm_showPlanilla_Tolerancia.frx":0354
      FormatStyle(4)  =   "frm_showPlanilla_Tolerancia.frx":0408
      FormatStyle(5)  =   "frm_showPlanilla_Tolerancia.frx":04E0
      FormatStyle(6)  =   "frm_showPlanilla_Tolerancia.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frm_showPlanilla_Tolerancia.frx":0678
   End
   Begin VB.CommandButton btnAceptar 
      Caption         =   "Guardar"
      Height          =   495
      Left            =   9480
      TabIndex        =   8
      Top             =   5820
      Width           =   1095
   End
   Begin VB.TextBox Txtcod_Fabrica 
      Height          =   285
      Left            =   2160
      MaxLength       =   3
      TabIndex        =   3
      Top             =   0
      Width           =   705
   End
   Begin VB.TextBox TxtNom_Fabrica 
      Height          =   285
      Left            =   2880
      TabIndex        =   2
      Top             =   0
      Width           =   3735
   End
   Begin VB.TextBox Txt_Centro 
      Height          =   315
      Left            =   2160
      MaxLength       =   8
      TabIndex        =   1
      Top             =   300
      Width           =   1335
   End
   Begin VB.TextBox Txt_Descosto 
      Height          =   315
      Left            =   3480
      TabIndex        =   0
      Top             =   300
      Width           =   3135
   End
   Begin FunctionsButtons.FunctButt btnBuscar 
      Height          =   495
      Left            =   9360
      TabIndex        =   7
      Top             =   450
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
      Caption         =   "Cambio masivo de minutos de tolerancia"
      Height          =   435
      Left            =   30
      TabIndex        =   16
      Top             =   5850
      Width           =   2025
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Minutos de tolerancia"
      Height          =   195
      Left            =   6900
      TabIndex        =   14
      Top             =   0
      Width           =   1515
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3960
      Top             =   5850
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Trabajador:"
      Height          =   195
      Left            =   1260
      TabIndex        =   6
      Top             =   690
      Width           =   810
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Fabrica:"
      Height          =   195
      Left            =   1485
      TabIndex        =   5
      Top             =   0
      Width           =   570
   End
   Begin VB.Label Label2 
      Caption         =   "Centro De Costo:"
      Height          =   255
      Left            =   840
      TabIndex        =   4
      Top             =   330
      Width           =   1215
   End
End
Attribute VB_Name = "frm_showPlanillaTolerancia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Snum_corre_planilla As String
Public Stip_Planilla As String
Public scod_fabrica As String
Public stip_trabajador As String
Public scod_trabajador As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sTipo As String

Private Sub btnAceptar_Click()
    If MsgBox("Seguro que desea cambiar los minutos de tolerancia...", vbQuestion + vbYesNo, Me.Caption) = vbNo Then
        Exit Sub
    End If
    Call Guardar

End Sub

Private Sub btnBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Call mostrar
    txtMinTolerancia.SetFocus

End Sub

Private Sub cmdCambiar_Click()
    If GridEX1.RowCount = 0 Then Exit Sub
    If Val(txtNewMinTolerancia) <= 0 Then
        MsgBox "La Nueva cantidad de minutos de tolerancia tiene que ser menor que cero...", vbInformation, Me.Caption
        txtNewMinTolerancia.SetFocus
        Exit Sub
    End If
    
    If Val(txtNewMinTolerancia) < Val(txtMinTolerancia) Then
        MsgBox "La cantidad de minutos de tolerancia a cambiar no puede ser menor a los minutos de tolerancia establecidos...", vbInformation, Me.Caption
        txtNewMinTolerancia.SetFocus
        Exit Sub
    End If
    
    GridEX1.MoveFirst

    For i = 1 To GridEX1.RowCount
        GridEX1.Value(GridEX1.Columns("Tolerancia").Index) = txtNewMinTolerancia
        GridEX1.MoveNext
    Next
    GridEX1.MoveFirst
    GridEX1.Update
    btnAceptar.SetFocus
End Sub

Private Sub cmdMinutosTolerancia_Click()
    frmConfiguracionMinTolerancia.Show 1
End Sub

Private Sub Form_Load()
    CARGAR_MINTOLERANCIA
'Txtcod_Fabrica.SetFocus
End Sub
Sub CARGAR_MINTOLERANCIA()
    txtMinTolerancia = DevuelveCampo("select MIN_TOLERANCIA_TARDANZA from rh_control", cCONNECT)
End Sub

Private Sub txtNewMinTolerancia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdCambiar.SetFocus
    Else
        SoloNumeros txtNewMinTolerancia, KeyAscii, False, 0, 2
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
End If
End Sub


Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
        If TxtCod_Trabajador <> "" Then
            
            Me.btnBuscar.SetFocus
        End If
    
End If

End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    
    If Txt_Centro = "" Then BuscaCosto 2
    End If
    
    If Txt_Centro <> "" Then
    
    'Me.btnBuscar.SetFocus
    Me.TxtCod_Trabajador.SetFocus
    
    End If

End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
    
End If
End Sub

'metodo para habilitar solo la columna sel
Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)

  Select Case ColIndex
    Case Is = GridEX1.Columns("Tolerancia").Index
      Cancel = False
    Case Else
      Cancel = True
    End Select

End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        
        Txt_Centro.SetFocus
    End If
    
End If

End Sub
Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "' and tip_trabajador='" & TxtTip_Trabajador & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Public Sub BuscaCosto(opcion As String)
Dim rstAux As ADODB.Recordset
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_CentroCosto '" & opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Txtcod_Fabrica & "'"
    
    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Centro = Trim(rstAux!cod_Cencost)
            Txt_Centro.Tag = Trim(rstAux!cod_Cencost)
            Txt_Descosto = Trim(rstAux!Descripcion)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Centro De costo (" & opcion & ")"
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
Dim sTipo As String
sTipo = "S"
    strSQL = " rh_Man_TG_Operario_Tolerancia_Tardanza '" & sTipo & "','" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Trim((Me.TxtTip_Trabajador.Text)) & "','" & Trim(Me.TxtCod_Trabajador.Text) & "','" & Trim(Me.Txt_Centro.Text) & "' "
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Call columnasG

Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
Public Sub columnasG()

    GridEX1.Columns("CODIGO").Width = 800
    GridEX1.Columns("CODIGO").Caption = "Codigo"
    GridEX1.Columns("CODIGO").HeaderAlignment = jgexAlignCenter
       
   
    GridEX1.Columns("Apellido_Paterno").Width = 1500
    GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Materno").Width = 1500
    GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
    
        
    GridEX1.Columns("Nombre_Trabajador").Width = 1500
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Fec_Ingreso").Width = 1200
    GridEX1.Columns("Fec_Ingreso").Caption = "FecIngreso"
    GridEX1.Columns("Fec_Ingreso").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cod_CenCost").Width = 1000
    GridEX1.Columns("Cod_CenCost").Caption = "Codigo"
    GridEX1.Columns("Cod_CenCost").HeaderAlignment = jgexAlignCenter
        
    GridEX1.Columns("Descripcion").Width = 2000
    GridEX1.Columns("Descripcion").Caption = "Centro Costo"
    GridEX1.Columns("Descripcion").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Tolerancia").Width = 800
    GridEX1.Columns("Tolerancia").Caption = "Tolerancia"
    GridEX1.Columns("Tolerancia").HeaderAlignment = jgexAlignCenter
End Sub


Public Sub Guardar()
Dim strSQL As String
On Error GoTo Fin
Dim sTipo As String
sTipo = "I"
Dim empresa As String
empresa = "001"

If Me.GridEX1.RowCount > 0 Then
     For i = 1 To GridEX1.RowCount
                  
      GridEX1.RowSelected(i) = True
      
      strSQL = " rh_Man_TG_Operario_Tolerancia_Tardanza '" & sTipo & "','" & empresa & "','" & Left(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 1) & "' ,'" & Right(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 4) & "','" & "" & "','" & GridEX1.Value(GridEX1.Columns("Tolerancia").Index) & "' "
       
      ExecuteSQL cCONNECT, strSQL
      
      Next i
End If

Call MsgBox("Se Cambio los Minutos de tardanza", vbExclamation, "Mensaje")

sTipo = "S"
strSQL = " rh_Man_TG_Operario_Tolerancia_Tardanza '" & sTipo & "','" & Trim(Me.Txtcod_Fabrica.Text) & "','" & Trim((Me.TxtTip_Trabajador.Text)) & "','" & Trim(Me.TxtCod_Trabajador.Text) & "','" & Trim(Me.Txt_Centro.Text) & "' "
    
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
Call columnasG


Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption


End Sub


