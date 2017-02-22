VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCasillerosPorFabrica 
   Caption         =   "CASILLEROS POR TRABAJADOR FABRICA"
   ClientHeight    =   7920
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10770
   LinkTopic       =   "Form1"
   ScaleHeight     =   7920
   ScaleWidth      =   10770
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraRango 
      BackColor       =   &H00C0C0C0&
      Caption         =   "RANGO DE CREACION"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2025
      Left            =   5070
      TabIndex        =   15
      Top             =   2610
      Visible         =   0   'False
      Width           =   3810
      Begin VB.TextBox txtUbicacion 
         Height          =   285
         Left            =   1005
         TabIndex        =   21
         Top             =   765
         Width           =   2610
      End
      Begin VB.TextBox txtNroAl 
         Height          =   285
         Left            =   2625
         TabIndex        =   7
         Top             =   420
         Width           =   975
      End
      Begin VB.TextBox txtNroDel 
         Height          =   285
         Left            =   1005
         TabIndex        =   6
         Top             =   435
         Width           =   1005
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   510
         Left            =   780
         TabIndex        =   8
         Top             =   1335
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCasillerosPorFabrica.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         BackColor       =   &H00C0C0C0&
         Caption         =   "UBICACION"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   60
         TabIndex        =   20
         Top             =   825
         Width           =   900
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0C0C0&
         Caption         =   "AL NRO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2040
         TabIndex        =   17
         Top             =   465
         Width           =   645
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0C0C0&
         Caption         =   "DEL NRO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   16
         Top             =   450
         Width           =   720
      End
   End
   Begin VB.Frame fraTrabajador 
      BackColor       =   &H00C0C0C0&
      Height          =   2265
      Left            =   2190
      TabIndex        =   13
      Top             =   2835
      Visible         =   0   'False
      Width           =   6345
      Begin MSComCtl2.DTPicker dtpFecAsignacion 
         Height          =   330
         Left            =   1275
         TabIndex        =   18
         Top             =   960
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   88014849
         CurrentDate     =   39174
      End
      Begin VB.TextBox TxtTip_Trabajador2 
         Height          =   285
         Left            =   1290
         TabIndex        =   2
         Top             =   480
         Width           =   555
      End
      Begin VB.TextBox TxtCod_Trabajador2 
         Height          =   285
         Left            =   1845
         TabIndex        =   3
         Top             =   480
         Width           =   885
      End
      Begin VB.TextBox TxtNom_Trabajador2 
         Height          =   285
         Left            =   2730
         TabIndex        =   4
         Top             =   480
         Width           =   3390
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   2025
         TabIndex        =   5
         Top             =   1500
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCasillerosPorFabrica.frx":0092
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0C0C0&
         Caption         =   "FECHA DE ASIGNACION"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   165
         TabIndex        =   19
         Top             =   930
         Width           =   1005
      End
      Begin VB.Label Label11 
         BackColor       =   &H00C0C0C0&
         Caption         =   "TRABAJADOR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   14
         Top             =   510
         Width           =   1065
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      Height          =   945
      Left            =   0
      TabIndex        =   11
      Top             =   -60
      Width           =   10785
      Begin VB.CommandButton cmdbuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "BUSCAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   9060
         TabIndex        =   22
         Top             =   240
         Width           =   1425
      End
      Begin VB.TextBox TxtNom_Fabrica 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1710
         TabIndex        =   1
         Top             =   300
         Width           =   4005
      End
      Begin VB.TextBox Txtcod_Fabrica 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   990
         MaxLength       =   3
         TabIndex        =   0
         Top             =   300
         Width           =   705
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "FABRICA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   12
         Top             =   315
         Width           =   705
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   5730
      TabIndex        =   9
      Top             =   7380
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"frmCasillerosPorFabrica.frx":0128
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6405
      Left            =   0
      TabIndex        =   10
      Top             =   900
      Width           =   10770
      _ExtentX        =   18997
      _ExtentY        =   11298
      Version         =   "2.0"
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmCasillerosPorFabrica.frx":0254
      DataMode        =   1
      HeaderFontName  =   "Verdana"
      HeaderFontBold  =   -1  'True
      HeaderFontSize  =   6.75
      HeaderFontWeight=   700
      FontName        =   "Tahoma"
      FontBold        =   -1  'True
      FontWeight      =   700
      ColumnHeaderHeight=   270
      ColumnsCount    =   2
      Column(1)       =   "frmCasillerosPorFabrica.frx":05A6
      Column(2)       =   "frmCasillerosPorFabrica.frx":066E
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCasillerosPorFabrica.frx":0712
      FormatStyle(2)  =   "frmCasillerosPorFabrica.frx":085A
      FormatStyle(3)  =   "frmCasillerosPorFabrica.frx":090A
      FormatStyle(4)  =   "frmCasillerosPorFabrica.frx":09BE
      FormatStyle(5)  =   "frmCasillerosPorFabrica.frx":0A96
      FormatStyle(6)  =   "frmCasillerosPorFabrica.frx":0B4E
      FormatStyle(7)  =   "frmCasillerosPorFabrica.frx":0C2E
      FormatStyle(8)  =   "frmCasillerosPorFabrica.frx":10E6
      ImageCount      =   1
      ImagePicture(1) =   "frmCasillerosPorFabrica.frx":1532
      PrinterProperties=   "frmCasillerosPorFabrica.frx":1884
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   450
      Top             =   6930
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCasillerosPorFabrica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String
Public scod_claseplanilla As String

 
Dim indicegrilla  As Long

 

Private Sub cmdbuscar_Click()
    indicegrilla = 1
    Call mostrar
End Sub

Private Sub dtpFecAsignacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt3.SetFocus
    End If
End Sub

Private Sub GridEX1_Click()
indicegrilla = GridEX1.Row
End Sub
Private Sub Form_Load()
dtpFecAsignacion.Value = Date
dtpFecAsignacion.Value = Null
    indicegrilla = 1

End Sub

'Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
'indicegrilla = 1
'Call mostrar
'End Sub


Sub mostrar()

On Error GoTo Fin
strSQL = " exec rh_muestra_casilleros_por_fabrica '" & Txtcod_Fabrica.Text & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


    GridEX1.Columns("Num_Casillero").Width = 1100
    GridEX1.Columns("Num_Casillero").Caption = "NUM CASILLERO"
    GridEX1.Columns("Num_Casillero").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("Fec_Creacion").Width = 1300
    GridEX1.Columns("Fec_Creacion").Caption = "FEC CREACION"
    
    GridEX1.Columns("tip_trabajador").Width = 600
    GridEX1.Columns("tip_trabajador").Caption = "TIP TRABAJADOR"
    GridEX1.Columns("tip_trabajador").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("cod_trabajador").Width = 600
    GridEX1.Columns("cod_trabajador").Caption = "CODIGO"

    GridEX1.Columns("trabajador").Width = 3900
    GridEX1.Columns("trabajador").Caption = "APELLIDOS Y NOMBRE"
    
    GridEX1.Columns("Fec_Asignacion").Width = 1100
    GridEX1.Columns("Fec_Asignacion").Caption = "FECHA DE ASIGNACION"

    GridEX1.Columns("Fec_Cese").Width = 1500
    GridEX1.Columns("Fec_Cese").Caption = "FECHA CESE"
    GridEX1.Columns("Fec_Cese").TextAlignment = jgexAlignLeft

    GridEX1.Columns("cod_fabrica").Visible = False
    GridEX1.Columns("Fec_Cese").ColumnType = jgexIconAndText
    
    GridEX1.RowSelected(indicegrilla) = True
    GridEX1.SetFocus

Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim fmtCon  As JSFmtCondition
    
If IsNull(RowBuffer.Value(GridEX1.Columns("Fec_Cese").Index)) Then
    RowBuffer.CellStyle(GridEX1.Columns("fec_cese").Index) = "EXPLOSIONADO"
 
Else

    RowBuffer.CellStyle(GridEX1.Columns("fec_cese").Index) = "PENDIENTE"
End If

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
    Case "IMPRIMIR"
      If GridEX1.RowCount = 0 Then Exit Sub
      Reporte
    Case "ADICIONAR"
      Call limpiardatos
      fraRango.Visible = True
      txtNroDel.SetFocus
    
    Case "MODIFICAR"
      If GridEX1.RowCount = 0 Then Exit Sub
      Call limpiardatos
      fraTrabajador.Visible = True
      TxtTip_Trabajador2.Text = Trim(GridEX1.Value(GridEX1.Columns("TIP_TRABAJADOR").Index))
      TxtCod_Trabajador2.Text = Trim(GridEX1.Value(GridEX1.Columns("COD_TRABAJADOR").Index))
      TxtNom_Trabajador2.Text = Trim(GridEX1.Value(GridEX1.Columns("TRABAJADOR").Index))
      If IsNull(GridEX1.Value(GridEX1.Columns("Fec_Asignacion").Index)) Then
      dtpFecAsignacion.Value = Date
      dtpFecAsignacion.Value = Null
      Else
      dtpFecAsignacion.Value = Trim(GridEX1.Value(GridEX1.Columns("Fec_Asignacion").Index))
      End If
      TxtTip_Trabajador2.SetFocus

    Case "SALIR"
        Unload Me
    End Select
End Sub
Sub Reporte()
On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String
Ruta = ""

Ruta = vRuta & "\RH_CASILLEROS_POR_TRABAJADOR.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", GridEX1.ADORecordset, Trim(TxtNom_Fabrica.Text)
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler Err, "Reporte"
End Sub


Sub limpiardatos()
    txtNroDel.Text = ""
    txtNroAl.Text = ""
    txtUbicacion.Text = ""
    TxtTip_Trabajador2.Text = ""
    TxtCod_Trabajador2.Text = ""
    TxtNom_Trabajador2.Text = ""
End Sub
Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
    Case "ACEPTAR"
        Call Modificar
    Case "CANCELAR"
       fraTrabajador.Visible = False
    End Select

End Sub

Sub Modificar()
On Error GoTo hand
    
        If MsgBox("Esta seguro de realizar la asigNAción", vbInformation + vbYesNo, "AVISO") = vbYes Then
                
 
                
            strSQL = " exec RH_MANTE_CASILLEROS_POR_FABRICA 'U','" & Trim(GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index)) & "'," & Trim(GridEX1.Value(GridEX1.Columns("NUM_CASILLERO").Index)) & ",'" & Trim(GridEX1.Value(GridEX1.Columns("UBICACION").Index)) & "','" & Trim(TxtTip_Trabajador2.Text) & "','" & Trim(TxtCod_Trabajador2.Text) & "','" & dtpFecAsignacion.Value & "',0,0"
            Call ExecuteSQL(cCONNECT, strSQL)
            fraTrabajador.Visible = False
            mostrar

        End If
     
    Exit Sub
hand:
    ErrorHandler Err, "Casilleros Personal"
    
End Sub




Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
    Case "ACEPTAR"
        Adicionar
    Case "CANCELAR"
       fraRango.Visible = False
    End Select
End Sub


Sub Adicionar()

On Error GoTo Fin
    
    
    strSQL = " exec RH_MANTE_CASILLEROS_POR_FABRICA 'I','" & Trim(Txtcod_Fabrica.Text) & "',0,'" & Trim(txtUbicacion.Text) & "','" & Trim(TxtTip_Trabajador2.Text) & "','" & Trim(TxtCod_Trabajador2.Text) & "',''," & Trim(txtNroDel.Text) & "," & Trim(txtNroAl.Text) & ""
    Call ExecuteSQL(cCONNECT, strSQL)
    fraRango.Visible = False
    mostrar

Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
       'FunctButt1.SetFocus
        cmdbuscar.SetFocus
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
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


Private Sub txtNroDel_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      If txtNroDel.Text <> "" Then
      txtNroAl.SetFocus
      End If
End If
End Sub

Private Sub txtNroAl_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      If txtNroAl.Text <> "" Then
      txtUbicacion.SetFocus
      End If
End If
End Sub

Private Sub txtUbicacion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      If txtUbicacion.Text <> "" Then
      FunctButt4.SetFocus
      End If
End If
End Sub




Private Sub TxtTip_Trabajador2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.TxtTip_Trabajador2.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR2(2)
            TxtCod_Trabajador2.SetFocus
        Else
            Call Me.BUSCA_TIPTRABAJADOR2(1)
            TxtCod_Trabajador2.SetFocus
        End If
End If
End Sub
Private Sub TxtCod_Trabajador2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR2(2)
     dtpFecAsignacion.SetFocus
End If

End Sub
Private Sub TxtNom_Trabajador2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR2(3)
        dtpFecAsignacion.SetFocus
    End If
End Sub
Sub BUSCATRABAJADOR2(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador2.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador2.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador2.Text & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador2.Text) & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "' and tip_trabajador like '%" & TxtTip_Trabajador2.Text & "%'"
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
    TxtTip_Trabajador2.Text = Codigo
    TxtCod_Trabajador2.Text = Descripcion
    TxtNom_Trabajador2.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Public Sub BUSCA_TIPTRABAJADOR2(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Tip_Planilla as 'Código' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.TxtTip_Trabajador2.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.TxtTip_Trabajador2.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.TxtTip_Trabajador2 = Trim(Codigo)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    TxtCod_Trabajador2.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

