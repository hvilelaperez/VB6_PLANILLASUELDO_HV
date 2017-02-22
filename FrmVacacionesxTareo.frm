VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmVacacionesXTareo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "INGRESO DE VACACIONES"
   ClientHeight    =   8925
   ClientLeft      =   0
   ClientTop       =   300
   ClientWidth     =   13350
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   6.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8925
   ScaleWidth      =   13350
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox CheckExpandir 
      BackColor       =   &H00C0C0C0&
      Caption         =   "EXPANDIR"
      ForeColor       =   &H000000FF&
      Height          =   180
      Left            =   12000
      TabIndex        =   13
      Top             =   1320
      Width           =   1185
   End
   Begin VB.CheckBox CheckTodos 
      BackColor       =   &H00C0C0C0&
      Caption         =   "TODOS"
      ForeColor       =   &H00FF0000&
      Height          =   180
      Left            =   11100
      TabIndex        =   12
      Top             =   1320
      Width           =   1035
   End
   Begin VB.Frame famCabecera 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1245
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   13335
      Begin VB.CommandButton cmdBuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&BUSCAR"
         Height          =   855
         Left            =   12090
         Picture         =   "FrmVacacionesxTareo.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   240
         Width           =   1005
      End
      Begin VB.TextBox txtTip_Planilla 
         Alignment       =   2  'Center
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2130
         TabIndex        =   9
         Top             =   210
         Width           =   345
      End
      Begin VB.OptionButton OptTrabajador 
         BackColor       =   &H00E0E0E0&
         Caption         =   "X TRABAJADOR"
         Height          =   180
         Index           =   2
         Left            =   180
         TabIndex        =   7
         Top             =   855
         Width           =   1935
      End
      Begin VB.TextBox txtcod_CentroCosto 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2130
         TabIndex        =   6
         Top             =   510
         Width           =   1275
      End
      Begin VB.TextBox txtDescripcion_CC 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3420
         TabIndex        =   5
         Top             =   510
         Width           =   5445
      End
      Begin VB.OptionButton OptTrabajador 
         BackColor       =   &H00E0E0E0&
         Caption         =   "X CENTRO DE COSTO"
         Height          =   180
         Index           =   1
         Left            =   180
         TabIndex        =   4
         Top             =   555
         Width           =   1965
      End
      Begin VB.TextBox txtCodTraFnd 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2130
         TabIndex        =   3
         Top             =   810
         Width           =   1275
      End
      Begin VB.TextBox txtDesTraFnd 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3420
         TabIndex        =   2
         Top             =   810
         Width           =   5445
      End
      Begin VB.OptionButton OptTrabajador 
         BackColor       =   &H00E0E0E0&
         Caption         =   "TODOS"
         Height          =   180
         Index           =   0
         Left            =   180
         TabIndex        =   1
         Top             =   255
         Value           =   -1  'True
         Width           =   1905
      End
   End
   Begin GridEX20.GridEX gvwIngresoVacaciones 
      Height          =   6315
      Left            =   0
      TabIndex        =   31
      Top             =   1170
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   11139
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BackColorGBBox  =   12632256
      FontName        =   "Tahoma"
      FontBold        =   0   'False
      FontSize        =   8.25
      FontWeight      =   400
      ColumnHeaderHeight=   270
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   1
      Column(1)       =   "FrmVacacionesxTareo.frx":0102
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmVacacionesxTareo.frx":01A6
      FormatStyle(2)  =   "FrmVacacionesxTareo.frx":02CE
      FormatStyle(3)  =   "FrmVacacionesxTareo.frx":037E
      FormatStyle(4)  =   "FrmVacacionesxTareo.frx":0432
      FormatStyle(5)  =   "FrmVacacionesxTareo.frx":055E
      FormatStyle(6)  =   "FrmVacacionesxTareo.frx":0616
      ImageCount      =   0
      PrinterProperties=   "FrmVacacionesxTareo.frx":06F6
   End
   Begin VB.Frame Frame3 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1515
      Left            =   0
      TabIndex        =   8
      Top             =   7410
      Width           =   13335
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H80000008&
         Height          =   885
         Left            =   210
         TabIndex        =   15
         Top             =   420
         Width           =   10605
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS DESC.FISICO TOMADO"
            ForeColor       =   &H00FFFFFF&
            Height          =   180
            Left            =   8280
            TabIndex        =   30
            Top             =   240
            Width           =   2115
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DDFTP :"
            ForeColor       =   &H00FF0000&
            Height          =   180
            Left            =   7620
            TabIndex        =   29
            Top             =   240
            Width           =   600
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS VAC. POR PAGAR"
            ForeColor       =   &H00FFFFFF&
            Height          =   180
            Left            =   5400
            TabIndex        =   28
            Top             =   450
            Width           =   1770
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DVP     :"
            ForeColor       =   &H00FF0000&
            Height          =   180
            Left            =   4740
            TabIndex        =   27
            Top             =   450
            Width           =   600
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IMP. VAC. PAGADAS"
            ForeColor       =   &H00FFFFFF&
            Height          =   180
            Left            =   2880
            TabIndex        =   25
            Top             =   450
            Width           =   1560
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "S/.VP :"
            ForeColor       =   &H00FF0000&
            Height          =   180
            Left            =   2280
            TabIndex        =   24
            Top             =   450
            Width           =   540
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS VAC. PAGADAS"
            ForeColor       =   &H00FFFFFF&
            Height          =   180
            Left            =   2880
            TabIndex        =   23
            Top             =   240
            Width           =   1605
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DVP :"
            ForeColor       =   &H00FF0000&
            Height          =   180
            Left            =   2280
            TabIndex        =   22
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS VACACIONES"
            ForeColor       =   &H00FFFFFF&
            Height          =   180
            Left            =   600
            TabIndex        =   21
            Top             =   240
            Width           =   1440
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DV :"
            ForeColor       =   &H00FF0000&
            Height          =   180
            Left            =   180
            TabIndex        =   20
            Top             =   240
            Width           =   315
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS ASIGNADOS"
            ForeColor       =   &H00FFFFFF&
            Height          =   180
            Left            =   600
            TabIndex        =   19
            Top             =   450
            Width           =   1365
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DA :"
            ForeColor       =   &H00FF0000&
            Height          =   180
            Left            =   180
            TabIndex        =   18
            Top             =   450
            Width           =   330
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DIAS SIN PAGO NO EN GP"
            ForeColor       =   &H00FFFFFF&
            Height          =   180
            Left            =   5400
            TabIndex        =   17
            Top             =   240
            Width           =   1965
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "DSNGP :"
            ForeColor       =   &H00FF0000&
            Height          =   180
            Left            =   4740
            TabIndex        =   16
            Top             =   240
            Width           =   615
         End
      End
      Begin VB.CommandButton cmdSalir 
         Caption         =   "SALIR"
         Height          =   345
         Left            =   11760
         TabIndex        =   11
         Top             =   870
         Width           =   1215
      End
      Begin VB.CommandButton cmdGuardar 
         Caption         =   "GUARDAR"
         Height          =   345
         Left            =   11760
         TabIndex        =   10
         Top             =   510
         Width           =   1215
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "CUADRO DE LEYENDA"
         Height          =   180
         Left            =   210
         TabIndex        =   26
         Top             =   270
         Width           =   1635
      End
   End
End
Attribute VB_Name = "FrmVacacionesXTareo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Indice As String
Public Codigo As String
Public Descripcion As String
Public sTipo As String
Public Tip_Planilla As String
Public num_corre As String
Private fabrica As String
Private sDiasVac As Integer
Private sDiasVacPen As Integer
Private diasVac  As Integer
Private C As Integer
Private blSW_Consulta As Boolean
Private blSW_Editando As Boolean
Private FechaAnterior As String


Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    blSW_Consulta = False
    Indice = 0
    txtTip_Planilla.Text = Tip_Planilla
    
    HabilitaCtrlBusqueda
    fabrica = "001"
End Sub

Private Sub HabilitaCtrlBusqueda()
    txtTip_Planilla.Enabled = False
    txtcod_CentroCosto.Enabled = True
    txtDescripcion_CC.Enabled = True
    txtCodTraFnd.Enabled = False
    txtDesTraFnd.Enabled = False
End Sub

'Private Sub gvwIngresoVacaciones_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
'
'   If ColIndex = 1 Or ColIndex = 6 Or ColIndex = 5 Then
'        If CBool(gvwIngresoVacaciones.Value(gvwIngresoVacaciones.Columns("CHK").Index)) = False Then
'            Cancel = True
'            Exit Sub
'        Else
'            FechaAnterior = OldValue
'            Cancel = False
'        End If
'   Else
'        If blSW_Editando = False Then
'            Cancel = True
'        Else
'            Cancel = False
'            FechaAnterior = OldValue
'        End If
'   End If
'
'End Sub

'Private Sub gvwIngresoVacaciones_AfterColEdit(ByVal ColIndex As Integer)
'    On Error GoTo SALTO_ERROR
'
'    blSW_Editando = False
'
'    If Not (ColIndex = 5 Or ColIndex = 6) Then Exit Sub
'    Dim iDiasVac As Integer
'    Dim iDiasPen As Integer
'
'    With gvwIngresoVacaciones
'        .Update
'        If CBool(.Value(.Columns("CHK").Index)) = True Then
'            iDiasVac = DateDiff("D", .Value(.Columns("FECHAINICIO").Index), .Value(.Columns("FECHAFIN").Index)) + 1
'            iDiasPen = .Value(.Columns("DIAS_VACACIONES_POR_PAGAR").Index)
'
'            If iDiasVac > iDiasPen Then
'                MsgBox "Rango de fechas no permitido, dias exceden a lo pendiente por pagar...", vbExclamation, Me.Caption
'
'                If ColIndex = 5 Then
'                    .Value(.Columns("FECHAINICIO").Index) = FechaAnterior
'                ElseIf ColIndex = 6 Then
'                    .Value(.Columns("FECHAFIN").Index) = FechaAnterior
'                End If
'
'            Else
'                If iDiasVac > 0 Then
'                    blSW_Editando = True
'                    .Value(.Columns("DIASASIGNADOS").Index) = iDiasVac
'                Else
'
'
'                    MsgBox "Rango de fechas no permitido,fecha inicial mayor que la final...", vbExclamation, Me.Caption
'                        If ColIndex = 5 Then
'                            .Value(.Columns("FECHAINICIO").Index) = FechaAnterior
'                        ElseIf ColIndex = 6 Then
'                            .Value(.Columns("FECHAFIN").Index) = FechaAnterior
'                        End If
'
'
'                End If
'
'            End If
'        End If
'    End With
'    Exit Sub
'SALTO_ERROR:
'    MsgBox Err.Description, vbCritical, Me.Caption
'End Sub

Private Sub gvwIngresoVacaciones_RowFormat(RowBuffer As GridEX20.JSRowData)
    If gvwIngresoVacaciones.RowCount = 0 Then Exit Sub
        
    Dim fmtConTipoRegistro As JSFmtCondition
    Set fmtConTipoRegistro = gvwIngresoVacaciones.FmtConditions.Add(gvwIngresoVacaciones.Columns("DIASASIGNADOS").Index, jgexConditionOperatorConstants.jgexGreaterThan, 0)

    With fmtConTipoRegistro.FormatStyle
        .ForeColor = &H8000&
        .FontSize = 8
    End With
End Sub

Private Sub OptTrabajador_Click(Index As Integer)
Indice = Index
Select Case Indice
Case 0
    txtTip_Planilla.Enabled = False
    txtcod_CentroCosto.Enabled = False
    txtDescripcion_CC.Enabled = False
    txtCodTraFnd.Enabled = False
    txtDesTraFnd.Enabled = False
    
    Call limpiactrlBus
    Set gvwIngresoVacaciones.ADORecordset = Nothing
    
Case 1
    txtTip_Planilla.Enabled = False
    txtcod_CentroCosto.Enabled = True
    txtDescripcion_CC.Enabled = True
    txtCodTraFnd.Enabled = False
    txtDesTraFnd.Enabled = False
    
    Call limpiactrlBus
    Set gvwIngresoVacaciones.ADORecordset = Nothing

Case 2
    txtTip_Planilla.Enabled = False
    txtcod_CentroCosto.Enabled = False
    txtDescripcion_CC.Enabled = False
    txtCodTraFnd.Enabled = True
    txtDesTraFnd.Enabled = True
    
    Call limpiactrlBus
    Set gvwIngresoVacaciones.ADORecordset = Nothing

End Select

End Sub

'''====================================inicio Busquedas

Private Sub txtcod_CentroCosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Call Busca_Opcion("Cod_CenCost", "Descripcion", "Rh_Centros_Costos  where ", txtcod_CentroCosto, txtDescripcion_CC, 1, Me)
End Sub

Private Sub txtDescripcion_CC_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Call Busca_Opcion("Cod_CenCost", "Descripcion", "Rh_Centros_Costos  where ", txtcod_CentroCosto, txtDescripcion_CC, 2, Me)
End Sub

Private Sub txtDesTraFnd_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Call Busca_Opcion("TIP_TRABAJADOR + COD_TRABAJADOR", "RTRIM(APELLIDO_PATERNO) + ' ' + RTRIM(APELLIDO_MATERNO) + ' ' + RTRIM(NOMBRE_TRABAJADOR)", "TG_OPERARIO  where Tip_Trabajador ='" & Trim(txtTip_Planilla.Text) & "' and  ", txtCodTraFnd, txtDesTraFnd, 1, Me)
End Sub
Private Sub txtCodTraFnd_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Call Busca_Opcion("TIP_TRABAJADOR + COD_TRABAJADOR", "RTRIM(APELLIDO_PATERNO) + ' ' + RTRIM(APELLIDO_MATERNO) + ' ' + RTRIM(NOMBRE_TRABAJADOR)", "TG_OPERARIO  where Tip_Trabajador ='" & Trim(txtTip_Planilla.Text) & "' and  ", txtCodTraFnd, txtDesTraFnd, 2, Me)
End Sub

Public Sub Busca_Opcion(strCampo1 As String, strCampo2 As String, strTabla As String, TxtCod As TextBox, txtDes As TextBox, opcion As Integer, frmME As Form)
On Error GoTo Fin

Dim rstAux As ADODB.Recordset, strSQL As String

    strSQL = "Select " & strCampo1 & " AS Cod," & strCampo2 & " as Descripcion from " & strTabla

    TxtCod = Trim(TxtCod)
    txtDes = Trim(txtDes)
    
    
    Select Case opcion
    Case 1: strSQL = strSQL & strCampo1 & " like '%" & TxtCod & "%'"
    Case 2: strSQL = strSQL & strCampo2 & " like '%" & txtDes & "%'"
    End Select
    
    strSQL = strSQL & " ORDER BY " & strCampo2 & " ASC "
    
    TxtCod = ""
    txtDes = ""
    
    With frmBusqGeneral
        Set .oPARENT = frmME
        .sQuery = strSQL
        .Cargar_Datos
        
        frmME.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        Else
          frmME.Codigo = ".."
        End If
        
        If frmME.Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod = Trim(rstAux!Cod)
            txtDes = Trim(rstAux!Descripcion)
            
            Select Case opcion
            Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
            Case 2: SendKeys "{TAB}"
            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & opcion & ")"
End Sub

'''====================================inicio carga datos
Private Sub cmdBuscar_Click()
    Call CARGA_GRID
End Sub
Public Sub CARGA_GRID()

    blSW_Consulta = True
    
    Set gvwIngresoVacaciones.ADORecordset = Nothing
    
    strSQL = "EXEC RH_CONSULTA_TRABAJADORES_PASE_DE_VACACIONES '" & Indice & "','" & fabrica & "','" & Trim(txtTip_Planilla.Text) & _
    "','" & num_corre & _
    "','" & Trim(txtcod_CentroCosto.Text) & _
    "','" & Trim(txtCodTraFnd.Text) & "'"
    
    Set gvwIngresoVacaciones.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Call Configurar_Grid
    
    blSW_Consulta = False

End Sub
    
'''configurar===========================
Public Sub Configurar_Grid()
    
    With gvwIngresoVacaciones
    
        For C = 1 To .Columns.Count
            With .Columns(C)
                '.Caption = UCase(.Caption)
                .HeaderAlignment = jgexAlignCenter
                '.TextAlignment = jgexAlignCenter
            End With
        Next C


        With .Columns("CHK")
             .Caption = Empty
             .Width = 450
        End With
        
        With .Columns("CENTRO_COSTO")
             .Caption = "CENTRO COSTO"
             .Visible = False
        End With
        
        With .Columns("trabajador")
             .Caption = "TRABAJADOR"
             .Visible = False
        End With
        
        With .Columns("CODIGO")
             .Caption = "CODIGO"
             .Width = 800
        End With
        With .Columns("Periodo")
             .Caption = "PERIODO"
             .Width = 800
        End With
        With .Columns("DIAS_VACACIONES")
             .Caption = "DV"
             .Width = 700
        End With
        
        With .Columns("FECHAINICIO")
             .Caption = "INICIO"
             .Width = 1000
        End With
        With .Columns("FECHAFIN")
             .Caption = "FIN"
             .Width = 1000
        End With
        
        With .Columns("DIASASIGNADOS")
             .Caption = "DA"
             .Width = 700
        End With
        
        With .Columns("DIAS_VACACIONES_PAGADAS")
             .Caption = "DVP"
             .Width = 700
        End With
        With .Columns("IMPORTE_VACACIONES_PAGADAS")
             .Caption = "S/.VP"
             .Width = 700
        End With

        With .Columns("DIAS_SIN_PAGO_NO_REG_EN_GP")
             .Caption = "DSNGP"
             .Width = 700
        End With
        '''DIAS_VACACIONES_POR_PAGAR
        With .Columns("DIAS_VACACIONES_POR_PAGAR")
             .Caption = "DIAS VAC. POR PAGAR"
             .Width = 700
        End With

        With .Columns("DIAS_DESC_FIS_TOMADO")
             .Caption = "DDFTP"
             .Width = 700
        End With
        
        
        Dim oGroup01 As GridEX20.JSGroup
        Dim oGroup02 As GridEX20.JSGroup
                
        Set oGroup01 = .Groups.Add(.Columns("CENTRO_COSTO").Index, jgexSortAscending)
        Set oGroup02 = .Groups.Add(.Columns("TRABAJADOR").Index, jgexSortAscending)
        
        .BackColorRowGroup = RGB(239, 235, 222)
        
        If CheckExpandir.Value = Checked Then
            .DefaultGroupMode = jgexDGMExpanded
        Else
            .DefaultGroupMode = jgexDGMCollapsed
        End If

    End With
    
End Sub
Private Sub limpiactrlBus()
    
    txtcod_CentroCosto.Text = ""
    txtDescripcion_CC.Text = ""
    txtCodTraFnd.Text = ""
    txtDesTraFnd.Text = ""

End Sub
'''========selec todos
Private Sub CheckTodos_Click()

    Dim Valor As String
    Dim i As Long
    Dim rs As ADODB.Recordset
    If CheckTodos.Value = Checked Then
        Valor = "1"
    Else
        Valor = "0"
    End If
    gvwIngresoVacaciones.MoveFirst
    Set rs = gvwIngresoVacaciones.ADORecordset
    rs.MoveFirst
    Do While Not rs.EOF
        rs("CHK") = Valor
        rs.MoveNext
    Loop

    rs.MoveFirst
    Set gvwIngresoVacaciones.ADORecordset = rs
    
    Call Configurar_Grid
End Sub
'''===============expandir
Private Sub CheckExpandir_Click()
    blSW_Consulta = True
    Dim rs As ADODB.Recordset
    
    Set rs = gvwIngresoVacaciones.ADORecordset
    Set gvwIngresoVacaciones.ADORecordset = rs
    
    Configurar_Grid
    
    blSW_Consulta = False
     
End Sub
Private Sub cmdGuardar_Click()
Call SALVAR_DATOS
'Call CARGA_GRID
End Sub
'''guardar===============================

Sub SALVAR_DATOS()
    On Error GoTo SALTO_ERROR

    Dim oRs As New ADODB.Recordset
    Dim sCodigo As String
    Dim sFechaInicio As String
    Dim sFechafin As String
    Dim sPeriodo As String
    Dim pc As String
    Dim sDiasxPagar As Integer
    
    pc = ComputerName
    
    gvwIngresoVacaciones.Update
    Set oRs = gvwIngresoVacaciones.ADORecordset
    
    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("CHK").Value) = True Then

            sCodigo = Right(oRs.Fields("CODIGO").Value, 4)
            sFechaInicio = oRs.Fields("fechainicio").Value
            sFechafin = oRs.Fields("fechafin").Value
            sPeriodo = oRs.Fields("periodo").Value
            sDiasxPagar = oRs.Fields("DIAS_VACACIONES_POR_PAGAR").Value


            strSQL = "EXEC RH_INSERTA_VACACIONES_TRABAJADORES '" & Trim(txtTip_Planilla.Text) & _
                                                  "', '" & num_corre & _
                                                  "', '" & fabrica & _
                                                  "', '" & Trim(txtTip_Planilla.Text) & _
                                                  "', '" & sCodigo & _
                                                  "', '" & vusu & _
                                                  "', '" & pc & _
                                                  "', '" & sFechaInicio & _
                                                  "', '" & sFechafin & _
                                                  "', '" & sPeriodo & _
                                                  "', '" & sDiasxPagar & "'"
                                                  
                                                  
            ExecuteSQL cCONNECT, strSQL
        
        End If
        
        oRs.MoveNext
    Loop


    MsgBox "Transacion(es) regstradas satisfactoriamente...", vbInformation, Me.Caption
    Exit Sub
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub


