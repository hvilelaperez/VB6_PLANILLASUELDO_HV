VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Show_LineaCredPersonal_Add 
   Caption         =   "Adicionar Prestamo"
   ClientHeight    =   6945
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9120
   LinkTopic       =   "Form1"
   ScaleHeight     =   6945
   ScaleWidth      =   9120
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3480
      TabIndex        =   4
      Top             =   6420
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Show_LineaCredPersonal_Add.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9125
      Begin VB.Frame Frame2 
         Height          =   4215
         Left            =   120
         TabIndex        =   13
         Top             =   1920
         Width           =   8870
         Begin GridEX20.GridEX GridEX1 
            Height          =   3940
            Left            =   60
            TabIndex        =   14
            Top             =   160
            Width           =   8725
            _ExtentX        =   15399
            _ExtentY        =   6959
            Version         =   "2.0"
            AutomaticSort   =   -1  'True
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            RowHeight       =   20
            Options         =   -1
            RecordsetType   =   1
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            DataMode        =   1
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "Frm_Show_LineaCredPersonal_Add.frx":0098
            Column(2)       =   "Frm_Show_LineaCredPersonal_Add.frx":0160
            FormatStylesCount=   6
            FormatStyle(1)  =   "Frm_Show_LineaCredPersonal_Add.frx":0204
            FormatStyle(2)  =   "Frm_Show_LineaCredPersonal_Add.frx":033C
            FormatStyle(3)  =   "Frm_Show_LineaCredPersonal_Add.frx":03EC
            FormatStyle(4)  =   "Frm_Show_LineaCredPersonal_Add.frx":04A0
            FormatStyle(5)  =   "Frm_Show_LineaCredPersonal_Add.frx":0578
            FormatStyle(6)  =   "Frm_Show_LineaCredPersonal_Add.frx":0630
            ImageCount      =   0
            PrinterProperties=   "Frm_Show_LineaCredPersonal_Add.frx":0710
         End
      End
      Begin VB.Frame Fra_TipoTrabajador 
         Height          =   1695
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   8870
         Begin MSComCtl2.DTPicker DpFIngreso_Ini 
            Height          =   285
            Left            =   1440
            TabIndex        =   11
            Top             =   1105
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   503
            _Version        =   393216
            Format          =   171704321
            CurrentDate     =   42618
         End
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1440
            MaxLength       =   1
            TabIndex        =   1
            Top             =   690
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1920
            MaxLength       =   4
            TabIndex        =   2
            Top             =   690
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2760
            TabIndex        =   3
            Top             =   690
            Width           =   3825
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   1440
            MaxLength       =   3
            TabIndex        =   7
            Top             =   285
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   2160
            TabIndex        =   6
            Top             =   285
            Width           =   4425
         End
         Begin MSComCtl2.DTPicker DpFIngreso_Fin 
            Height          =   285
            Left            =   3480
            TabIndex        =   12
            Top             =   1105
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   503
            _Version        =   393216
            Format          =   171769857
            CurrentDate     =   42618
         End
         Begin FunctionsButtons.FunctButt FunctBuscar 
            Height          =   615
            Left            =   6960
            TabIndex        =   15
            Top             =   360
            Width           =   1650
            _ExtentX        =   2910
            _ExtentY        =   873
            Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
            Orientacion     =   1
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1600
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Ingreso :                                   hasta"
            Height          =   195
            Left            =   240
            TabIndex        =   10
            Top             =   1125
            Width           =   3075
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   240
            TabIndex        =   9
            Top             =   720
            Width           =   810
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   240
            TabIndex        =   8
            Top             =   300
            Width           =   570
         End
      End
   End
End
Attribute VB_Name = "Frm_Show_LineaCredPersonal_Add"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Private Sub Form_Load()
    DpFIngreso_Ini.Value = Format(Date - 180, "dd/mm/yyyy")
    DpFIngreso_Fin.Value = Date
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            Mostrar
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
     Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and Fec_Cese is null"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and Fec_Cese is null"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and Fec_Cese is null"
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

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)

    If ColIndex = GridEX1.Columns("Sel").Index Then
       Cancel = False
    Else
       Cancel = True
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    TxtTip_Trabajador.SetFocus
End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    FunctBuscar.SetFocus
End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
    FunctBuscar.SetFocus
End If
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And Me.Visible Then
    KeyAscii = 0
    TxtTip_Trabajador = UCase(TxtTip_Trabajador)
    TxtCod_Trabajador.SetFocus
End If

End Sub

Sub Grabar()
On Error GoTo errx
Dim I As Integer, Max As Integer, Num_Sel As Integer

With GridEX1
    .Redraw = False: .MoveFirst
    
    Num_Sel = 0
    For I = 1 To .RowCount
        If (.Value(.Columns("Sel").Index) <> 0) Then
           Num_Sel = Num_Sel + 1
        End If
        .MoveNext
    Next
    
    If Num_Sel = 0 Then
       MsgBox "Seleccione al Personal..", vbCritical + vbOKOnly, msgTitulo
       .Redraw = True
       Exit Sub
    End If

    .MoveFirst
    For I = 1 To .RowCount
        If (.Value(.Columns("Sel").Index) <> 0) Then

           strSQL = "Rh_Up_Adicionar_LineaCredito_Personal 'I'," & _
           "'" & .Value(.Columns("Cod_Fabrica").Index) & "','" & .Value(.Columns("Tip_Trabajador").Index) & "','" & .Value(.Columns("Cod_Trabajador").Index) & "'," & _
           "" & .Value(.Columns("Linea_Credito").Index) & ",'" & vusu & "'"
           ExecuteCommandSQL cCONNECT, strSQL
        End If
        .MoveNext
    Next
    .Redraw = True
    MsgBox "Datos Transmitidos Correctamente..", vbInformation, Me.Caption
    Unload Me
Exit Sub

errx:
    .Redraw = True
    MsgBox Err.Description, vbCritical, Me.Caption
    Screen.MousePointer = vbDefault

End With

End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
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
            If iRows = 1 And Opcion = 1 And _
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

Private Sub TxtTip_Trabajador_LostFocus()
    TxtTip_Trabajador_KeyPress 13
End Sub

Sub Mostrar()
Dim strSQL As String
On Error GoTo Fin
Dim scod_fabrica As String
With GridEX1

    scod_fabrica = Txtcod_Fabrica
        
    strSQL = "Rh_Sm_Muestra_LineaCredito_Personal_Add '" & scod_fabrica & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & DpFIngreso_Ini & "','" & DpFIngreso_Fin & "'"
    
    .ClearFields
    Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    .ContinuousScroll = True
    .Row = 1

    .Columns("Sel").Width = 440
    
    .Columns("Cod_Fabrica").Width = 0
    .Columns("Tip_Trabajador").Width = 0
    .Columns("Cod_Trabajador").Width = 0
          
    .Columns("Codigo").Width = 800
    .Columns("Codigo").Caption = "Codigo"
    .Columns("Codigo").HeaderAlignment = jgexAlignCenter
    .Columns("Codigo").TextAlignment = jgexAlignCenter
    
    .Columns("Apellidos_Nombres").Width = 3330
    .Columns("Apellidos_Nombres").Caption = "Apellidos y Nombres"
    .Columns("Apellidos_Nombres").HeaderAlignment = jgexAlignCenter
    .Columns("Apellidos_Nombres").TextAlignment = jgexAlignLeft
    
    .Columns("Fec_Ingreso").Width = 1150
    .Columns("Fec_Ingreso").Caption = "Fecha Ing"
    .Columns("Fec_Ingreso").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Ingreso").TextAlignment = jgexAlignCenter
    
    .Columns("Sueldo_Bruto").Width = 1350
    .Columns("Sueldo_Bruto").Caption = "Sueldo Bruto"
    .Columns("Sueldo_Bruto").HeaderAlignment = jgexAlignCenter
    .Columns("Sueldo_Bruto").TextAlignment = jgexAlignRight
    .Columns("Sueldo_Bruto").Format = "#,##0.00"
    
    .Columns("Linea_Credito").Width = 1350
    .Columns("Linea_Credito").Caption = "Linea de Credito"
    .Columns("Linea_Credito").HeaderAlignment = jgexAlignCenter
    .Columns("Linea_Credito").TextAlignment = jgexAlignRight
    .Columns("Linea_Credito").Format = "#,##0.00"
    
    .Columns("Sel").ColumnType = jgexIconAndText

    .Columns("Sel").ColumnType = jgexCheckBox
    .Columns("Sel").EditType = jgexEditCheckBox
    .AllowEdit = True
    
    .Columns("Sel").HeaderAlignment = jgexAlignCenter
    .Columns("Sel").TextAlignment = jgexAlignCenter
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End With
End Sub



