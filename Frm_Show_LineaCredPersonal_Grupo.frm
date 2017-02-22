VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Show_LineaCredPersonal_Grupo 
   Caption         =   "Venta Interna - Agrupado"
   ClientHeight    =   7005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11520
   LinkTopic       =   "Form1"
   ScaleHeight     =   7005
   ScaleWidth      =   11520
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox FrmRevetir_Grupo 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1845
      Left            =   3240
      ScaleHeight     =   1815
      ScaleWidth      =   5385
      TabIndex        =   18
      Top             =   2280
      Visible         =   0   'False
      Width           =   5415
      Begin VB.PictureBox Frm1 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   1830
         Left            =   -10
         ScaleHeight     =   1800
         ScaleWidth      =   5265
         TabIndex        =   19
         Top             =   -10
         Width           =   5300
         Begin VB.CommandButton CmdCerrar 
            Caption         =   "&Cerrar"
            Height          =   310
            Left            =   3720
            TabIndex        =   22
            Top             =   1320
            Width           =   1335
         End
         Begin VB.TextBox Txt_Grupo 
            Alignment       =   2  'Center
            Height          =   310
            Left            =   3840
            TabIndex        =   21
            Text            =   "0"
            Top             =   555
            Width           =   1215
         End
         Begin VB.CommandButton CmdRevertir 
            Caption         =   "&Actualizar"
            Height          =   310
            Left            =   2400
            TabIndex        =   20
            Top             =   1320
            Width           =   1335
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   1
            X1              =   0
            X2              =   5280
            Y1              =   1080
            Y2              =   1080
         End
         Begin VB.Label Lbl1 
            Alignment       =   2  'Center
            Caption         =   "REVERTIR GRUPO"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Index           =   0
            Left            =   0
            TabIndex        =   24
            Top             =   55
            Width           =   5250
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   0
            X1              =   0
            X2              =   5880
            Y1              =   270
            Y2              =   270
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "REVERTIR GRUPO NRO. :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   165
            Index           =   3
            Left            =   195
            TabIndex        =   23
            Top             =   600
            Width           =   1875
         End
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   1
      Top             =   6420
      Width           =   4875
      _ExtentX        =   8599
      _ExtentY        =   900
      Custom          =   $"Frm_Show_LineaCredPersonal_Grupo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1125
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11505
      Begin VB.Frame Frame2 
         Height          =   4815
         Left            =   120
         TabIndex        =   9
         Top             =   1320
         Width           =   11280
         Begin GridEX20.GridEX GridEX1 
            Height          =   4530
            Left            =   60
            TabIndex        =   10
            Top             =   165
            Width           =   11115
            _ExtentX        =   19606
            _ExtentY        =   7990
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
            Column(1)       =   "Frm_Show_LineaCredPersonal_Grupo.frx":014A
            Column(2)       =   "Frm_Show_LineaCredPersonal_Grupo.frx":0212
            FormatStylesCount=   6
            FormatStyle(1)  =   "Frm_Show_LineaCredPersonal_Grupo.frx":02B6
            FormatStyle(2)  =   "Frm_Show_LineaCredPersonal_Grupo.frx":03EE
            FormatStyle(3)  =   "Frm_Show_LineaCredPersonal_Grupo.frx":049E
            FormatStyle(4)  =   "Frm_Show_LineaCredPersonal_Grupo.frx":0552
            FormatStyle(5)  =   "Frm_Show_LineaCredPersonal_Grupo.frx":062A
            FormatStyle(6)  =   "Frm_Show_LineaCredPersonal_Grupo.frx":06E2
            ImageCount      =   0
            PrinterProperties=   "Frm_Show_LineaCredPersonal_Grupo.frx":07C2
         End
      End
      Begin VB.Frame Fra_TipoTrabajador 
         Height          =   1215
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   11280
         Begin VB.ComboBox CbEmpresa 
            Height          =   315
            Left            =   5520
            TabIndex        =   16
            Top             =   670
            Width           =   1440
         End
         Begin VB.CheckBox ChkGrupo 
            Alignment       =   1  'Right Justify
            Caption         =   "Mostrar Venta Pendiente Agrupar"
            Height          =   375
            Left            =   7200
            TabIndex        =   13
            Top             =   240
            Value           =   1  'Checked
            Width           =   1935
         End
         Begin VB.Frame FrmGrupo 
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   7220
            TabIndex        =   12
            Top             =   690
            Visible         =   0   'False
            Width           =   2055
            Begin VB.TextBox TxtCod_Grupo 
               Height          =   285
               Left            =   1200
               MaxLength       =   3
               TabIndex        =   14
               Top             =   0
               Width           =   740
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Grupo Nro. :"
               Height          =   195
               Left            =   0
               TabIndex        =   15
               Top             =   30
               Width           =   870
            End
         End
         Begin MSComCtl2.DTPicker DpFIngreso_Ini 
            Height          =   285
            Left            =   1200
            TabIndex        =   7
            Top             =   675
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   503
            _Version        =   393216
            Format          =   169869313
            CurrentDate     =   42618
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   4
            Top             =   285
            Width           =   945
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   2160
            TabIndex        =   3
            Top             =   285
            Width           =   4785
         End
         Begin MSComCtl2.DTPicker DpFIngreso_Fin 
            Height          =   285
            Left            =   3240
            TabIndex        =   8
            Top             =   675
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   503
            _Version        =   393216
            Format          =   169934849
            CurrentDate     =   42618
         End
         Begin FunctionsButtons.FunctButt FunctBuscar 
            Height          =   615
            Left            =   9480
            TabIndex        =   11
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
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Origen :"
            Height          =   195
            Left            =   4860
            TabIndex        =   17
            Top             =   720
            Width           =   555
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "F. Emisión:                                     hasta"
            Height          =   195
            Left            =   240
            TabIndex        =   6
            Top             =   720
            Width           =   2820
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   240
            TabIndex        =   5
            Top             =   300
            Width           =   570
         End
      End
   End
End
Attribute VB_Name = "Frm_Show_LineaCredPersonal_Grupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub CbEmpresa_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub ChkGrupo_Click()
    TxtCod_Grupo.Text = ""
    If ChkGrupo.Value = 1 Then
        FrmGrupo.Visible = False
    Else
        FrmGrupo.Visible = True
    End If
End Sub

Private Sub CmdCerrar_Click()
    FrmRevetir_Grupo.Visible = False
End Sub

Private Sub CmdRevertir_Click()
On Error GoTo Fin
Dim sTit As String

    If Len(Txt_Grupo.Text) = 0 Then Exit Sub
    If CDbl(Txt_Grupo.Text) = 0 Then Exit Sub
    
    sTit = "Revertir Grupo - Venta Interna"
    If MsgBox("Esta Seguro de Revertir el Grupo???", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Grupo_Adicionar_Venta_Interna 'D','" & _
                   GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "',9999," & _
                   CInt(Txt_Grupo) & ",'" & _
                   vusu & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    Call CmdCerrar_Click
    Call mostrar
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub

Private Sub Form_Load()
    DpFIngreso_Ini.Value = "01/" & Format(Date, "mm/yyyy")
    DpFIngreso_Fin.Value = Date
    
    strSQL = "exec Rh_Sm_Muestra_Origen_Venta"
    strSQL = VBsprintf(strSQL)
    Call LlenaCombo(CbEmpresa, strSQL, cCONNECT)
    
    FrmRevetir_Grupo.Top = 2280
    FrmRevetir_Grupo.Left = 3600
    FrmRevetir_Grupo.Width = 5310
    FrmRevetir_Grupo.Height = 1845
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            mostrar
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADIONAR_GRUPO"
     Grabar
Case "REVERTIR_GRUPO"
     If GridEX1.RowCount = 0 Then Exit Sub
     FrmRevetir_Grupo.Visible = True
     Txt_Grupo.Text = ""
     Txt_Grupo.SelStart = 0: Txt_Grupo.SelLength = 50: Txt_Grupo.SetFocus
Case "IMPRIMIR"
     If GridEX1.RowCount = 0 Then Exit Sub
     Imprimir
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If CDbl(Trim(GridEX1.Value(GridEX1.Columns("Cod_Grupo").Index))) > 0 Then
        Cancel = True
    Else
        If ColIndex = GridEX1.Columns("Sel").Index Then
           Cancel = False
        Else
           Cancel = True
        End If
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
End If
End Sub

Sub Grabar()
On Error GoTo errx
Dim I As Integer, MAX As Integer, Num_Sel As Integer, vCOD_GRUPO As Integer, sTit As String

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
    
    sTit = "Generar Grupo - Venta Interna"
    If MsgBox("Esta Seguro de Generar el Grupo???", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "SELECT MAX(ISNULL(COD_GRUPO,0)) FROM SVRSQLNAM.DBNAMASTE.DBO.Tb_Venta_Interna"
    vCOD_GRUPO = CInt(Trim(DevuelveCampo(strSQL, cCONNECT))) + 1
    
    If vCOD_GRUPO = 0 Then Exit Sub
    .MoveFirst
    For I = 1 To .RowCount
        If (.Value(.Columns("Sel").Index) <> 0) Then
           strSQL = "Rh_Up_Grupo_Adicionar_Venta_Interna 'I'," & _
           "'" & .Value(.Columns("Cod_Fabrica").Index) & "'," & .Value(.Columns("Cod_VentaInterna").Index) & "," & vCOD_GRUPO & "," & _
           "'" & vusu & "'"
           ExecuteCommandSQL cCONNECT, strSQL
        End If
        .MoveNext
    Next
    .Redraw = True
    MsgBox "Proceso Realizado Correctamente..", vbInformation, Me.Caption
    Call mostrar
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

Sub mostrar()
On Error GoTo Fin
Dim scod_fabrica As String
With GridEX1

    If Len(Txtcod_Fabrica) = 0 Then MsgBox "Indicar la Fabrica..", vbInformation, Me.Caption: Txtcod_Fabrica.SetFocus: Exit Sub
    If Len(CbEmpresa) = 0 Then MsgBox "Indicar el Origen..", vbInformation, Me.Caption: CbEmpresa.SetFocus: Exit Sub
    If DpFIngreso_Ini.Value > DpFIngreso_Fin.Value Then MsgBox "Verifique el Intervalo de Fechas..", vbInformation, Me.Caption: DpFIngreso_Ini.SetFocus: Exit Sub
        
    scod_fabrica = Txtcod_Fabrica
        
    strSQL = "Rh_Sm_Muestra_Venta_Interna '" & scod_fabrica & "','" & DpFIngreso_Ini & "','" & DpFIngreso_Fin & "','" & Trim(CbEmpresa.Text) & "', " & IIf(TxtCod_Grupo.Text = "", 0, TxtCod_Grupo.Text) & ", '" & IIf(ChkGrupo.Value = 1, "S", "") & "'"

    .ClearFields
    Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    .ContinuousScroll = True
    .Row = 1

    .Columns("Sel").Width = 440
    
    .Columns("Cod_Fabrica").Width = 0
    .Columns("Tip_Trabajador").Width = 0
    .Columns("Cod_Trabajador").Width = 0
    .Columns("Cod_VentaInterna").Width = 0

    .Columns("Codigo").Width = 800
    .Columns("Codigo").Caption = "Codigo"
    .Columns("Codigo").HeaderAlignment = jgexAlignCenter
    .Columns("Codigo").TextAlignment = jgexAlignCenter

    .Columns("Apellidos_Nombres").Width = 2500
    .Columns("Apellidos_Nombres").Caption = "Apellidos y Nombres"
    .Columns("Apellidos_Nombres").HeaderAlignment = jgexAlignCenter
    .Columns("Apellidos_Nombres").TextAlignment = jgexAlignLeft

    .Columns("Fec_Emision").Width = 1100
    .Columns("Fec_Emision").Caption = "F.Emision"
    .Columns("Fec_Emision").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Emision").TextAlignment = jgexAlignCenter

    .Columns("Cod_TipDoc").Width = 500
    .Columns("Cod_TipDoc").Caption = "TD"
    .Columns("Cod_TipDoc").HeaderAlignment = jgexAlignCenter
    .Columns("Cod_TipDoc").TextAlignment = jgexAlignCenter
    
    .Columns("Ser_Docum").Width = 600
    .Columns("Ser_Docum").Caption = "Serie"
    .Columns("Ser_Docum").HeaderAlignment = jgexAlignCenter
    .Columns("Ser_Docum").TextAlignment = jgexAlignCenter

    .Columns("Num_Docum").Width = 950
    .Columns("Num_Docum").Caption = "Numero"
    .Columns("Num_Docum").HeaderAlignment = jgexAlignCenter
    .Columns("Num_Docum").TextAlignment = jgexAlignCenter

    .Columns("Imp_Consumido").Width = 1300
    .Columns("Imp_Consumido").Caption = "Imp.Consumido"
    .Columns("Imp_Consumido").HeaderAlignment = jgexAlignCenter
    .Columns("Imp_Consumido").TextAlignment = jgexAlignRight
    .Columns("Imp_Consumido").Format = "#,##0.00"
    
    .Columns("Imp_Cancelado").Width = 1250
    .Columns("Imp_Cancelado").Caption = "Imp.Cancelado"
    .Columns("Imp_Cancelado").HeaderAlignment = jgexAlignCenter
    .Columns("Imp_Cancelado").TextAlignment = jgexAlignRight
    .Columns("Imp_Cancelado").Format = "#,##0.00"

    .Columns("Cod_Grupo").Width = 600
    .Columns("Cod_Grupo").Caption = "Grupo"
    .Columns("Cod_Grupo").HeaderAlignment = jgexAlignCenter
    .Columns("Cod_Grupo").TextAlignment = jgexAlignCenter
    .Columns("Cod_Grupo").Format = "#,##0;-#,##0; "
    
    .Columns("Reg_Vale").Width = 800
    .Columns("Reg_Vale").Caption = "Reg.Vale"
    .Columns("Reg_Vale").HeaderAlignment = jgexAlignCenter
    .Columns("Reg_Vale").TextAlignment = jgexAlignCenter
    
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

Private Sub TxtCod_Grupo_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(TxtCod_Grupo, KeyAscii, False, 0)
End Sub
Sub Imprimir()

Dim rs As New ADODB.Recordset, strSQL As String, sTitulo1 As String
On Error GoTo ErrorHandler

    If Len(Txtcod_Fabrica) = 0 Then MsgBox "Indicar la Fabrica..", vbInformation, Me.Caption: Txtcod_Fabrica.SetFocus: Exit Sub
    If Len(CbEmpresa) = 0 Then MsgBox "Indicar el Origen..", vbInformation, Me.Caption: CbEmpresa.SetFocus: Exit Sub
    If DpFIngreso_Ini.Value > DpFIngreso_Fin.Value Then MsgBox "Verifique el Intervalo de Fechas..", vbInformation, Me.Caption: DpFIngreso_Ini.SetFocus: Exit Sub
     
    scod_fabrica = Txtcod_Fabrica
    strSQL = "Rh_Sm_Muestra_Venta_Interna '" & scod_fabrica & "','" & DpFIngreso_Ini & "','" & DpFIngreso_Fin & "','" & CbEmpresa.Text & "', " & IIf(TxtCod_Grupo.Text = "", 0, TxtCod_Grupo.Text) & ", '" & IIf(ChkGrupo.Value = 1, "S", "") & "'"
    
    Set rs = GetRecordset(cCONNECT, strSQL)
    
    If rs.RecordCount = 0 Then
          MsgBox "No se han encontrado datos bajo los criterios indicados......", vbExclamation
          Exit Sub
    End If
    
    Dim oo As Object
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptVentaInterna_Agrupado.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, rs, CStr(CbEmpresa.Text), CStr(TxtCod_Grupo.Text)
    Set oo = Nothing
    
    Exit Sub
ErrorHandler:
        MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
  
End Sub

