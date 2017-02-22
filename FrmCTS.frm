VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmCTS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta De Planilla"
   ClientHeight    =   8880
   ClientLeft      =   765
   ClientTop       =   1155
   ClientWidth     =   14250
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8880
   ScaleWidth      =   14250
   Visible         =   0   'False
   Begin VB.Frame FrmImpresionComprobante 
      Caption         =   "Imprimir Comprobante CTS"
      Height          =   1455
      Left            =   3960
      TabIndex        =   33
      Top             =   3240
      Visible         =   0   'False
      Width           =   5775
      Begin VB.ComboBox cmb_Estableci 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   960
         Width           =   2175
      End
      Begin MSComCtl2.DTPicker DTPFechaImpresion 
         Height          =   375
         Left            =   1920
         TabIndex        =   34
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   110362625
         CurrentDate     =   43602
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   1110
         Left            =   4320
         TabIndex        =   36
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   1958
         Custom          =   $"FrmCTS.frx":0000
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Establecimiento:"
         Height          =   195
         Left            =   240
         TabIndex        =   38
         Top             =   1080
         Width           =   1155
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   240
         X2              =   4080
         Y1              =   840
         Y2              =   840
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fecha de Impresion:"
         Height          =   195
         Left            =   240
         TabIndex        =   35
         Top             =   480
         Width           =   1440
      End
   End
   Begin VB.Frame fraImprimirResumen 
      Caption         =   "Imprimir Resumen"
      Height          =   1935
      Left            =   4320
      TabIndex        =   25
      Top             =   4200
      Width           =   3975
      Begin VB.OptionButton optcontable 
         Caption         =   "Resumen CTS Por Centro Costo Contable"
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   960
         Width           =   3495
      End
      Begin VB.OptionButton optResumenCTSCC 
         Caption         =   "Resumen CTS Por Centro Costo"
         Height          =   255
         Left            =   240
         TabIndex        =   27
         Top             =   600
         Width           =   3495
      End
      Begin VB.OptionButton optResumenCTS 
         Caption         =   "Resumen CTS"
         Height          =   255
         Left            =   240
         TabIndex        =   26
         Top             =   240
         Width           =   2055
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   840
         TabIndex        =   32
         Top             =   1320
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmCTS.frx":0099
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   14175
      Begin VB.Frame Frame2 
         Caption         =   "Ordenar por "
         Height          =   825
         Left            =   7740
         TabIndex        =   28
         Top             =   240
         Width           =   2085
         Begin VB.OptionButton optOrdenar 
            Caption         =   "Nombre Trabajador"
            Height          =   225
            Index           =   1
            Left            =   120
            TabIndex        =   30
            Top             =   540
            Value           =   -1  'True
            Width           =   1905
         End
         Begin VB.OptionButton optOrdenar 
            Caption         =   "Centro de Costo"
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   29
            Top             =   270
            Width           =   1695
         End
      End
      Begin VB.Frame frTrabajador 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   6000
         TabIndex        =   22
         Top             =   1200
         Visible         =   0   'False
         Width           =   6015
         Begin VB.TextBox TxtTip_Trabajador 
            Enabled         =   0   'False
            Height          =   285
            Left            =   915
            MaxLength       =   1
            TabIndex        =   11
            Text            =   "E"
            Top             =   15
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1395
            MaxLength       =   4
            TabIndex        =   12
            Top             =   15
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2235
            TabIndex        =   13
            Top             =   15
            Width           =   3105
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   0
            TabIndex        =   23
            Top             =   60
            Width           =   810
         End
      End
      Begin VB.Frame FrCC 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   6000
         TabIndex        =   20
         Top             =   1080
         Visible         =   0   'False
         Width           =   6015
         Begin VB.TextBox txtCC_Cod 
            Height          =   285
            Left            =   1320
            MaxLength       =   5
            TabIndex        =   9
            Top             =   120
            Width           =   1335
         End
         Begin VB.TextBox txtCC_Des 
            Height          =   285
            Left            =   2640
            TabIndex        =   10
            Top             =   120
            Width           =   3135
         End
         Begin VB.Label Label2 
            Caption         =   "Centro De Costo"
            Height          =   255
            Left            =   0
            TabIndex        =   21
            Top             =   120
            Width           =   1215
         End
      End
      Begin VB.TextBox txtTipo_Cod 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   2
         Top             =   600
         Width           =   585
      End
      Begin VB.TextBox txtTipo_Des 
         Height          =   285
         Left            =   1920
         TabIndex        =   3
         Top             =   600
         Width           =   3705
      End
      Begin VB.TextBox txtPeriodo_Cod 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   4
         Text            =   "1"
         Top             =   960
         Width           =   585
      End
      Begin VB.TextBox txtPeriodo_Des 
         Height          =   285
         Left            =   1920
         TabIndex        =   5
         Top             =   960
         Width           =   3705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1920
         TabIndex        =   1
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   0
         Top             =   240
         Width           =   585
      End
      Begin VB.OptionButton Opt_Todos 
         Caption         =   "&Todos"
         Height          =   255
         Left            =   285
         TabIndex        =   6
         Top             =   1320
         Value           =   -1  'True
         Width           =   1215
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   10200
         TabIndex        =   14
         Top             =   360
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
      Begin VB.OptionButton Opt_Costo 
         Caption         =   "&Centro De costo"
         Height          =   255
         Left            =   1800
         TabIndex        =   7
         Top             =   1320
         Width           =   1455
      End
      Begin VB.OptionButton Opt_Trabajador 
         Caption         =   "Tra&bajador"
         Height          =   255
         Left            =   4080
         TabIndex        =   8
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Tipo :"
         Height          =   195
         Left            =   285
         TabIndex        =   19
         Top             =   600
         Width           =   405
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Periodo:"
         Height          =   195
         Left            =   360
         TabIndex        =   18
         Top             =   960
         Width           =   585
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   285
         TabIndex        =   17
         Top             =   240
         Width           =   570
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   2040
      TabIndex        =   15
      Top             =   8185
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   1005
      Custom          =   $"FrmCTS.frx":0132
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1800
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6375
      Left            =   0
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   1680
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   11245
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
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmCTS.frx":036F
      Column(2)       =   "FrmCTS.frx":0437
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmCTS.frx":04DB
      FormatStyle(2)  =   "FrmCTS.frx":0613
      FormatStyle(3)  =   "FrmCTS.frx":06C3
      FormatStyle(4)  =   "FrmCTS.frx":0777
      FormatStyle(5)  =   "FrmCTS.frx":084F
      FormatStyle(6)  =   "FrmCTS.frx":0907
      ImageCount      =   0
      PrinterProperties=   "FrmCTS.frx":09E7
   End
End
Attribute VB_Name = "FrmCTS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Public Snum_corre_planilla As String
Public Stip_planilla As String
Public sCod_fabrica As String
Public Stip_trabajador As String
Public sCod_Trabajador As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sopcion As String

Dim oPrint As LibraryVB.clsPrintFile
Dim ContaFilas_Boleta As Integer, vcod_trabajador As String
Attribute vcod_trabajador.VB_VarUserMemId = 1073938443
Dim Total_Ingresos As Double, Total_egresos As Double, Total_Aportes As Double
Attribute Total_Ingresos.VB_VarUserMemId = 1073938445
Attribute Total_egresos.VB_VarUserMemId = 1073938445
Attribute Total_Aportes.VB_VarUserMemId = 1073938445
Dim Tipo_Impresion As Boolean, Aux As Integer
Attribute Tipo_Impresion.VB_VarUserMemId = 1073938448
Attribute Aux.VB_VarUserMemId = 1073938448

Dim Cadena As String
Attribute Cadena.VB_VarUserMemId = 1073938450
Dim i As Long
Attribute i.VB_VarUserMemId = 1073938451
Dim vTrabajador As String
Attribute vTrabajador.VB_VarUserMemId = 1073938452
Dim Rs As New ADODB.Recordset
Attribute Rs.VB_VarUserMemId = 1073938453
Dim sImprimir_PDF As Boolean




Private Sub cmb_Estableci_GotFocus()
Call CARGA_COMBOS
End Sub

Private Sub cmb_Estableci_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Me.FunctButt4.SetFocus
End If
End Sub


Private Sub Form_Load()
    vNumFilas_Boleta = 30
    ContaFilas_Boleta = 20
    vcod_trabajador = ""
    Total_Ingresos = 0
    Total_egresos = 0
    Total_Aportes = 0
    Me.fraImprimirResumen.Visible = False
    CARGA_COMBOS
    DTPFechaImpresion = Date
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

    Select Case ActionName

        Case "IMPRIMIRCTS"
            sImprimir_PDF = False
            If GridEX1.RowCount = 0 Then Exit Sub
            If MsgBox("Esta seguro de Imprimir CTS", vbInformation + vbYesNo, "AVISO") = vbYes Then FrmImpresionComprobante.Visible = True 'Imprime_CTS
        Case "IMPRIMIRCTS_PDF"
            sImprimir_PDF = True
            If GridEX1.RowCount = 0 Then Exit Sub
            If MsgBox("Esta seguro de Imprimir CTS", vbInformation + vbYesNo, "AVISO") = vbYes Then FrmImpresionComprobante.Visible = True 'Imprime_CTS
        
        Case "IMPRESU"
            ' Reporte
            Me.fraImprimirResumen.Visible = True
            Me.optResumenCTS.SetFocus
        Case "BASECOMPUTABLE"
            Load frmCTSDetalleConceptos
            frmCTSDetalleConceptos.sCod_fabrica = Txtcod_Fabrica.Text
            frmCTSDetalleConceptos.sTIPO_PLANILLA = txtTipo_Cod.Text
            frmCTSDetalleConceptos.Num_Corre_Cts = txtPeriodo_Cod.Text
            frmCTSDetalleConceptos.Stip_trabajador = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
            frmCTSDetalleConceptos.sCod_Trabajador = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
            frmCTSDetalleConceptos.BUSCAR
            frmCTSDetalleConceptos.Show vbModal
            Set frmCTSDetalleConceptos = Nothing
        Case "DETALLECTS"
            DetalleCTS
        Case "SALIR"
            Unload Me
    End Select

End Sub

Sub BUSCAR()

    Dim strSQL As String

    On Error GoTo Fin

    strSQL = "Rh_Muestra_Cts '" & Txtcod_Fabrica & "','" & txtTipo_Cod & "'," & txtPeriodo_Cod & ",'" & txtCC_Cod & "','" & TxtCod_Trabajador & "','" & IIf(optOrdenar(0).Value, "0", "1") & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

    GridEX1.Columns("Nombre").Width = 3135
    GridEX1.Columns("Cod_Trabajador").Width = 675
    GridEX1.Columns("Cod_Trabajador").Caption = "Cod"
    GridEX1.Columns("Cod_Cuenta_Cts").Width = 1410
    GridEX1.Columns("Cod_Cuenta_Cts").Caption = "Cuenta CTS"
    GridEX1.Columns("Ocupacion").Width = 1455
    GridEX1.Columns("Centro_Costo").Width = 1650
    GridEX1.Columns("Fec_Ingreso").Width = 1080
    GridEX1.Columns("Fec_Ingreso").Caption = "Fec Ingreso"
    GridEX1.Columns("Total_Remuneracion").Width = 1245
    GridEX1.Columns("Total_Remuneracion").Caption = "Tot Remuneracion"
    GridEX1.Columns("Total_Remuneracion").Format = "###,###.00"
    GridEX1.Columns("Deposito_Soles").Width = 1035
    GridEX1.Columns("Deposito_Soles").Caption = "Deposito S/."
    GridEX1.Columns("Deposito_Soles").Format = "###,###.00"
    GridEX1.Columns("Deposito_Moneda_Soles_Cts").Width = 1095
    GridEX1.Columns("Deposito_Moneda_Soles_Cts").Caption = "Dep. CTS $/."
    GridEX1.Columns("Deposito_Moneda_Soles_Cts").Format = "###,###.00"
    GridEX1.Columns("Num_Dias_Computados").Width = 800
    GridEX1.Columns("Num_Dias_Computados").Caption = "Dias Comp"
    GridEX1.Columns("Cod_CenCost").Visible = False
    GridEX1.Columns("Num_Dias_Computados").Caption = "Dias Comp"
    GridEX1.Columns("Deposito_Moneda_Dolares_Cts").Width = 1095
    GridEX1.Columns("Deposito_Moneda_Dolares_Cts").Caption = "Dep. CTS $/."
    GridEX1.Columns("Deposito_Moneda_Dolares_Cts").Format = "###,###.00"

    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    BUSCAR
End Sub

Sub Limpia()
    TxtCod_Trabajador = ""
    TxtNom_Trabajador = ""
    txtCC_Cod = ""
    txtCC_Des = ""
    FrCC.Visible = False
    frTrabajador.Visible = False
End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "CANCELAR"
            Me.fraImprimirResumen.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If sImprimir_PDF = False Then
                Imprime_CTS
            Else
                Imprime_CTS_PDF
            End If
        Case "CANCELAR"
            Me.FrmImpresionComprobante.Visible = False
    End Select
End Sub

Private Sub Opt_Costo_Click()
    Limpia
    FrCC.Visible = True
    txtCC_Cod.SetFocus
End Sub

Private Sub Opt_Todos_Click()
    Limpia
End Sub

Private Sub Opt_Trabajador_Click()
    Limpia
    frTrabajador.Visible = True
    TxtCod_Trabajador.SetFocus
End Sub





Private Sub txtCC_Cod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call Busca_Opcion("Cod_CenCost", "Descripcion", "Rh_Centros_Costos Where Cod_Fabrica = '" & Txtcod_Fabrica & "' and ", txtCC_Cod, txtCC_Des, 1, Me)
End Sub

Private Sub txtCC_Des_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call Busca_Opcion("Cod_CenCost", "Descripcion", "Rh_Centros_Costos Where Cod_Fabrica = '" & Txtcod_Fabrica & "' and ", txtCC_Cod, txtCC_Des, 2, Me)
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call Busca_Opcion("Cod_Fabrica", "Nom_Fabrica", "Tg_Empresa Where ", Txtcod_Fabrica, TxtNom_Fabrica, 1, Me)
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call Busca_Opcion("cod_trabajador", "(LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador)))", " tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "' and ", TxtCod_Trabajador, TxtNom_Trabajador, 1, Me)
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call Busca_Opcion("Cod_Fabrica", "Nom_Fabrica", "Tg_Empresa Where ", Txtcod_Fabrica, TxtNom_Fabrica, 2, Me)
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call Busca_Opcion("cod_trabajador", "(LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador)))", " tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "' and ", TxtCod_Trabajador, TxtNom_Trabajador, 2, Me)
End Sub


Sub Reporte()
    On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim oRs As New ADODB.Recordset
    Dim sRutaLogo As String
    If GridEX1.RowCount = 0 Then Exit Sub
    Set oo = CreateObject("excel.application")


    If Me.optResumenCTS Then
        oo.Workbooks.Open App.Path & "\RptResumenCTS.XLT"

    ElseIf Me.optcontable Then
        strSQL = "Rh_Muestra_Cts '" & Txtcod_Fabrica & "','" & txtTipo_Cod & "'," & txtPeriodo_Cod & ",'" & txtCC_Cod & "','" & TxtCod_Trabajador & "','2'"
        Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
        oo.Workbooks.Open App.Path & "\RptCTSXCentroCosto.XLT"

    Else
        oo.Workbooks.Open App.Path & "\RptCTSXCentroCosto.XLT"

    End If


    oo.Visible = True
    oo.DisplayAlerts = False
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    If optcontable Then
        oo.Run "REPORTE", sRutaLogo, oRs, " Desde el " & txtPeriodo_Des & "  Personal " & txtTipo_Des, TxtNom_Fabrica
    Else
        oo.Run "REPORTE", sRutaLogo, GridEX1.ADORecordset, " Desde el " & txtPeriodo_Des & "  Personal " & txtTipo_Des, TxtNom_Fabrica
    End If

    Set oo = Nothing

    Exit Sub

ErrorImpresion:

    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Sub Imprime_CTS()

    On Error GoTo ErrorImpresion

    Dim Cadena As String
    Dim vConfirma As Variant
    Dim vTrabajador As String
    Dim Rs As New ADODB.Recordset
    Dim dTotal As Double
    Dim aTotal As Double
    Dim gTotal As Double
    Dim Contador As Integer
    Dim LineaD As String
    Dim Fecha_Impresion As Date
    Dim fabrica As String
    Const Linea As String = "---------------------------------------------------------------------------------------------------------"
    Const LineaT As String = "                                                                                            ------------"
    Dim Det_Sal As String
    Dim sLinea As String
    Dim dtotalAdic  As Double
    Dim concepto As String

    vTrabajador = ""
    
    If cmb_Estableci.Text = "" Then
        MsgBox "favor de ingresar el establecimiento", vbCritical, "AVISO"
        Exit Sub
    End If

    Fecha_Impresion = DTPFechaImpresion 'CDate(InputBox("Ingrese Fecha de Impresion :", "IMPORTANTE", Date))

    If MsgBox("La Fecha Impresion es Correcta : " & CStr(Fecha_Impresion), vbQuestion + vbYesNo, "IMPORTANTE") = vbNo Then Exit Sub

    Screen.MousePointer = vbHourglass

    Set Rs = GetRecordset(cCONNECT, "Rh_Impresion_Cts '" & Txtcod_Fabrica & "','" & txtTipo_Cod & "'," & txtPeriodo_Cod & ",'" & txtCC_Cod & "','" & TxtCod_Trabajador & "','" & IIf(optOrdenar(0).Value, "0", "1") & "','" & Left(Trim(cmb_Estableci), 2) & "'")

    If Rs.BOF Or Rs.EOF Then
        MsgBox "No hay Regitros ha Imprimir", vbInformation + vbCritical, "AVISO"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If

    Set oPrint = New clsPrintFile

    Close #1

    Open "c:\Cts.txt" For Output As #1

    Plin Chr(27) & "C" & Chr(66)

    With Rs

        .MoveFirst

        Do While Not .EOF
            ilin = 0

            Plin Chr(15) & " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin !DES_FABRICA
            Plin Trim(Left(!Direccion, InStr(1, !Direccion, "ZARATE", vbTextCompare) + 0))
            Plin Trim(Right(!Direccion, Len(!Direccion) - Len(Left(!Direccion, InStr(1, !Direccion, "ZARATE", vbTextCompare) + 0))))
            Plin " "
            Plin " "
            Plin Space(25) & "LIQUIDACION COMPENSACION POR TIEMPO DE SERVICIOS"
            Plin Space(32) & "DECRETO LEGISLATIVO Nº 650"
            '   Plin Space(32) & !Base_Legal ' "DECRETO SUPREMO Nº001-97TR"
            Plin " "
            Plin " "
            Plin " "
            Plin "APELLIDOS Y NOMBRES         :     " & Trim(!Nombre)
            
            
            Plin "CODIGO                      :     " & !Cod_Trabajador
            Plin "CUENTA DE C.T.S.            :     " & !Cod_Cuenta_Cts
            Plin "OCUPACION                   :     " & !Ocupacion
            Plin "FECHA INGRESO               :     " & !fec_ingreso
            Plin "PERIODO QUE SE LIQUIDA      :     " & !Periodo
            Plin "DIAS COMPUTABLES            :     " & !Base_Legal2 & "" & Trim(CStr(!Num_Dias_Computados)) & " DIAS "    '"D: LEG. 650 ART. 8 - " & Trim(CStr(!Num_Dias_Computados)) & " DIAS "
            'Plin "DIAS COMPUTABLES            :     Trim(CStr(!Num_Dias_Computados)) & " DIAS "    '"D: LEG. 650 ART. 8 - " & Trim(CStr(!Num_Dias_Computados)) & " DIAS "
            Plin "REMUNERACION COMPUTABLE     :     " & "S/." & Format(!Total_Remuneracion, "###,###.00")
            Plin "FECHA DE DEPOSITO           :     " & CStr(Fecha_Impresion)
            Plin " "
            Plin Linea
            fabrica = Left(!DES_FABRICA, 10)
            If fabrica = "HILANDERIA" Then
                fabrica = "HIALPESA"
            Else
                'fabrica = "COTTON BELL"
                strSQL = "select NOM_FABRICA from tg_empresa where cod_fabrica ='" & Txtcod_Fabrica & "'"
                fabrica = DevuelveCampo(strSQL, cCONNECT)
            End If
            vcod_trabajador = UCase(Trim(!Cod_Trabajador))
            dTotal = 0
            Contador = 0
            aTotal = 0
 
            Det_Sal = "DETALLE DEL " & !Glosa_Sueldo & "         :     "
            Do While vcod_trabajador = UCase(Trim(!Cod_Trabajador))
                If !Tipo = "REMCOMP" Then
                    If dTotal = 0 Then
                        'Plin Det_Sal & Space(30) & !Concepto & Space(15 - Len(!Concepto)) & " S/." & Space(40 - Len(!Concepto & Space(15 - Len(!Concepto)) & " S/.") - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
                        'Plin Det_Sal & !Concepto & Space(45 - Len(!Concepto)) & " S/." & Space(40 - Len(!Concepto & Space(45 - Len(!Concepto)) & " S/.") - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
                        Plin Det_Sal & Space(10) & Left(!concepto, 35) & Space(35 - Len(Left(!concepto, 35))) & " S/." & Space(50 - Len(!concepto & Space(25 - Len(Left(!concepto, 25))) & " S/.") - Len(Format(!importe, "###,###.00"))) & Format(!importe, "###,###.00")
                    Else
                        'Plin Space(30 + Len(Det_Sal)) & !Concepto & Space(40 - Len(!Concepto) - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
                        'Plin Space(5 + Len(Det_Sal)) & !Concepto & Space(40 - Len(!Concepto) - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
                         Plin Space(10 + Len(Det_Sal)) & !concepto & Space(60 - Len(!concepto) - Len(Format(!importe, "###,###.00"))) & Format(!importe, "###,###.00")
                    End If
                    dTotal = dTotal + !importe
                    
                ElseIf !Tipo = "ADICION" Then

'                             If dTotal = 0 Then
'                                Plin Det_Sal & Space(10) & !Concepto & Space(35 - Len(!Concepto)) & " S/." & Space(50 - Len(!Concepto & Space(35 - Len(!Concepto)) & " S/.") - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
'                              Else
'                                Plin Space(10 + Len(Det_Sal)) & !Concepto & Space(60 - Len(!Concepto) - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
'                              End If
                             concepto = !concepto
                             dtotalAdic = dtotalAdic + !importe
                              'dTotal = dTotal + !Importe
                               'End If
                    
                Else
              
                    If Contador = 0 Then
                        Plin LineaT
                        Plin Space(104 - Len(Format(dTotal, "###,###.00"))) & Format(dTotal, "###,###.00")
                        Plin LineaT
                        Plin ""
                        Plin "DEPOSITARIO                 :     " & UCase(!nom_banco)
                        Plin "MONEDA                      :     " & UCase(!nom_moneda_deposito)
                        Plin Linea
                        Plin ""
                        LineaD = "CAL. COMPESACION " & "( ( " & Format(dTotal, "###,###.00") & " / 12" & ") X 6 ) X ( " & CInt(CStr(!Num_Dias_Computados)) & " / " & Trim(CStr(!Dias_Periodo)) & " DIAS )"
                        Plin LineaD & Space(80 - Len(LineaD)) & "S/." & Space(21 - Len(Format(!Deposito_Soles_Calculo_Original, "###,###.00"))) & Format(!Deposito_Soles_Calculo_Original, "###,###.00")
                        Plin ""
                        Plin ""
                        Plin "CONCEPTOS ADICIONALES(" & CInt(CStr(!Num_Dias_Trabajados_CTS_Anterior_No_Pagada)) & " DIAS)"
                        
                        If !Imp_Interes_Moneda_CTS > 0 Then
                            LineaD = "INTERES GENERADO"
                            Plin LineaD & Space(80 - Len(LineaD)) & "   " & Space(21 - Len(Format(!Imp_Interes_Moneda_CTS, "###,###.00"))) & Format(!Imp_Interes_Moneda_CTS, "###,###.00") + ""
                            Plin LineaT + ""
                            sLinea = "                                                                                S/."
            
                            Plin sLinea & Space(21 - Len(Format(gTotal + !Imp_Interes_Moneda_CTS, "###,###.00"))) & Format(gTotal + !Imp_Interes_Moneda_CTS, "###,###.00") + ""
                            Plin LineaT + ""
                        Else
                            Plin ""
                        End If
                        
                        If !Imp_Ret_Judicial > 0 Then
                            LineaD = "RETENCIÓN JUDICIAL"
                            Plin LineaD & Space(80 - Len(LineaD)) & "   " & Space(21 - Len(Format(!Imp_Ret_Judicial, "###,###.00"))) & Format(!Imp_Ret_Judicial, "###,###.00") + ""
                            Plin LineaT + ""
                            sLinea = "                                                                                S/."
            
                            Plin sLinea & Space(21 - Len(Format(gTotal, "###,###.00"))) & Format(gTotal, "###,###.00") + ""
                            Plin LineaT + ""
                        Else
                            Plin ""
                        End If
                    End If

                    Plin !concepto & Space(40 + Len(Det_Sal)) & Space(60 - Len(!concepto) - Len(Format(!importe, "###,###.00"))) & Format(!importe, "###,###.00")
                    aTotal = aTotal + !importe
                    Contador = Contador + 1
                End If
                .MoveNext
                If .EOF Then Exit Do
            Loop
            .MovePrevious


            If Contador = 0 Then

                Plin LineaT
                sLinea = "                                                                                S/."

                Plin sLinea & Space(21 - Len(Format(dTotal, "###,###.00"))) & Format(dTotal, "###,###.00")
                Plin LineaT
                Plin ""
                Plin "DEPOSITARIO                 :     " & UCase(!nom_banco)
                Plin "MONEDA                      :     " & "NUEVOS SOLES"
                Plin Linea
                Plin ""
                LineaD = "CAL. COMPENSACION " & "( ( " & Format(dTotal, "###,###.00") & " / 12" & ") X 6 ) X ( " & CInt(CStr(!Num_Dias_Computados)) & " / " & Trim(CStr(!Dias_Periodo)) & " DIAS )"
                Plin LineaD & Space(80 - Len(LineaD)) & "S/." & Space(21 - Len(Format(!Deposito_Soles_Calculo_Original, "###,###.00"))) & Format(!Deposito_Soles_Calculo_Original, "###,###.00")
                
                
                If dtotalAdic > 0 Then
'                              If dTotal = 0 Then
'                                Plin Det_Sal & Space(10) & !Concepto & Space(35 - Len(!Concepto)) & " S/." & Space(50 - Len(!Concepto & Space(35 - Len(!Concepto)) & " S/.") - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
'                              Else
'                                Plin Space(10 + Len(Det_Sal)) & !Concepto & Space(60 - Len(!Concepto) - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
'                              End If
                    Plin concepto & Space(10 + Len(Det_Sal)) & Space(57 - Len(concepto) - Len(Format(dtotalAdic, "###,###.00"))) & Space(3) & Format(dtotalAdic, "###,###.00")
                    gTotal = !Deposito_Print + dtotalAdic
                    Plin LineaT
                    sLinea = "                                                                                S/."
                    Plin sLinea & Space(21 - Len(Format(gTotal, "###,###.00"))) & Format(gTotal, "###,###.00")
                    Plin LineaT
                    dtotalAdic = 0
                Else
                 gTotal = !Deposito_Print
                End If
                
                If !Imp_Interes_Moneda_CTS > 0 Then
                    LineaD = "INTERES GENERADO"
                    Plin LineaD & Space(80 - Len(LineaD)) & "   " & Space(21 - Len(Format(!Imp_Interes_Moneda_CTS, "###,###.00"))) & Format(!Imp_Interes_Moneda_CTS, "###,###.00") + ""
                    Plin LineaT + ""
                    sLinea = "                                                                                S/."
    
                    Plin sLinea & Space(21 - Len(Format(gTotal + !Imp_Interes_Moneda_CTS, "###,###.00"))) & Format(gTotal + !Imp_Interes_Moneda_CTS, "###,###.00") + ""
                    Plin LineaT + ""
                Else
                    Plin ""
                End If
                
                If !Imp_Ret_Judicial > 0 Then
                    LineaD = "RETENCIÓN JUDICIAL"
                    Plin LineaD & Space(80 - Len(LineaD)) & "   " & Space(21 - Len(Format(!Imp_Ret_Judicial, "###,###.00"))) & Format(!Imp_Ret_Judicial, "###,###.00") + ""
                    Plin LineaT + ""
                    sLinea = "                                                                                S/."
    
                    Plin sLinea & Space(21 - Len(Format(gTotal, "###,###.00"))) & Format(gTotal, "###,###.00") + ""
                    Plin LineaT + ""
                Else
                    Plin ""
                    Plin ""
                    Plin ""
                End If
            
            Else
                Plin LineaT
                Plin Space(104 - Len(Format(!Deposito_Soles, "###,###.00"))) & Format(!Deposito_Soles, "###,###.00")
                gTotal = !Deposito_Print
                'Plin Space(104 - Len(Format(aTotal + !Deposito_Soles_Calculo_Original, "###,###.00"))) & Format(aTotal + !Deposito_Soles_Calculo_Original, "###,###.00")
                'gTotal = aTotal + !Deposito_Soles_Calculo_Original
            End If

            gTotal = gTotal + !Imp_Interes_Moneda_CTS
            
            Plin ""
            Plin ""
            'Plin "T/C :" & Format(!Tip_Cambio, "##.000") & Space(10) & "USD $  " & !Deposito_Moneda_Cts
            Plin ""
            Plin ""
            Plin "DECLARO HABER RECIBIDO DE " & UCase(!DES_FABRICA) & " LA SUMA DE " & !simbolo_moneda & " " & Format(gTotal, "###,###.00") & " POR CONCEPTO DE MI COMPENSACION POR TIEMPO"
            Plin "DE SERVICIOS SEGUN LIQUIDACION QUE SE DETALLA LA MISMA QUE HA SIDO DEPOSITADA DE ACUERDO A  MI SOLICITUD"
            Plin ""
            Plin ""
            Plin ""
            Plin Space(90) & "LIMA  " & CStr(Fecha_Impresion)
            Plin ""
            Plin ""
            Plin "                  --------------------                    --------------------                 "
            Plin "                      P/" & fabrica & "                      " & Trim(!Nombre)

            .MoveNext

            If Rs.EOF Then Exit Do

            Plin Chr(12)

        Loop

    End With

    Close #1

    If Txtcod_Fabrica.Text = "001" Then
        vConfirma = MsgBox("Desea Imprimir", vbYesNo + vbQuestion, "Confirmación")

        If vConfirma = vbNo Then
            EjecBatch ("notepad c:\cts.txt")
        Else
            oPrint.SendPrint "c:\Cts.txt"
        End If

        Set oPrint = Nothing
    Else
        EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\cts.txt-//-c:\cts1.txt-//-windows-1252-//-ibm850-//-")

        vConfirma = MsgBox("Desea Imprimir", vbYesNo + vbQuestion, "Confirmación")

        If vConfirma = vbNo Then
            EjecBatch ("notepad c:\cts1.txt")
        Else
            oPrint.SendPrint "c:\Cts1.txt"
        End If

        Set oPrint = Nothing
    End If

    Screen.MousePointer = vbDefault
    

    If vConfirma = vbYes Then
        MsgBox "Se ha Mandado la Impresion Satisfactoriamente", vbInformation, "AVISO"
    End If

    Me.FrmImpresionComprobante.Visible = False
    'cmb_Estableci = ""
    Call CARGA_COMBOS

    Exit Sub

ErrorImpresion:

    Screen.MousePointer = vbDefault
    ErrorHandler err, "Impresion CTS"

End Sub

Sub Imprime_CTS_PDF()
Dim sTexto As String
Dim sRuta_Boleta_Pdf As String

    On Error GoTo ErrorImpresion
    Dim oo As Object
    
    Dim Cadena As String
    Dim vConfirma As Variant
    Dim vTrabajador As String
    Dim Rs As New ADODB.Recordset
    Dim dTotal As Double
    Dim aTotal As Double
    Dim gTotal As Double
    Dim Contador As Integer
    Dim LineaD As String
    Dim Fecha_Impresion As Date
    Dim fabrica As String
    Const Linea As String = "---------------------------------------------------------------------------------------------------------"
    Const LineaT As String = "                                                                                            ------------"
    Dim Det_Sal As String
    Dim sLinea As String
    Dim dtotalAdic  As Double
    Dim concepto As String

    vTrabajador = ""
    
    If cmb_Estableci.Text = "" Then
        MsgBox "favor de ingresar el establecimiento", vbCritical, "AVISO"
        Exit Sub
    End If

    Fecha_Impresion = DTPFechaImpresion 'CDate(InputBox("Ingrese Fecha de Impresion :", "IMPORTANTE", Date))

    If MsgBox("La Fecha Impresion es Correcta : " & CStr(Fecha_Impresion), vbQuestion + vbYesNo, "IMPORTANTE") = vbNo Then Exit Sub

    Screen.MousePointer = vbHourglass

    Set Rs = GetRecordset(cCONNECT, "Rh_Impresion_Cts '" & Txtcod_Fabrica & "','" & txtTipo_Cod & "'," & txtPeriodo_Cod & ",'" & txtCC_Cod & "','" & TxtCod_Trabajador & "','" & IIf(optOrdenar(0).Value, "0", "1") & "','" & Left(Trim(cmb_Estableci), 2) & "'")

    If Rs.BOF Or Rs.EOF Then
        MsgBox "No hay Regitros ha Imprimir", vbInformation + vbCritical, "AVISO"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If

    '******Si no existe la carpeta la creamos
    If Dir("c:\Boletas_PDF", vbDirectory) = vbNullString Then
        MkDir ("c:\Boletas_PDF")
    End If
    
    '********NUMERO DE ARCHIVOS
        Dim Fichero As String
        Dim numF As Integer
        numF = 0
        Fichero = Dir("c:\Boletas_PDF\*.pdf")
        Do While Fichero <> ""
          numF = numF + 1
          Fichero = Dir
        Loop
    
    '******Limpiamos la carpeta
    If numF > 0 Then
        Kill ("c:\Boletas_PDF\*.pdf")
    End If

    With Rs

        .MoveFirst

        Do While Not .EOF

''            Plin Chr(15) & " "
''            Plin " "
''            Plin " "
''            Plin " "
''            Plin " "
''            Plin " "
''            Plin " "

            sTexto = ""
            sTexto = sTexto + !DES_FABRICA + "|"
            sTexto = sTexto + Trim(Right(!Direccion, Len(!Direccion) - Len(Left(!Direccion, InStr(1, !Direccion, "ZARATE", vbTextCompare) + 0)))) + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + Space(25) & "LIQUIDACION COMPENSACION POR TIEMPO DE SERVICIOS" + "|"
            sTexto = sTexto + Space(32) & "DECRETO LEGISLATIVO Nº 650" + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + "APELLIDOS Y NOMBRES         :     " & Trim(!Nombre) + "|"


            sTexto = sTexto + "CODIGO                      :     " & !Cod_Trabajador + "|"
            sTexto = sTexto + "CUENTA DE C.T.S.            :     " & !Cod_Cuenta_Cts + "|"
            sTexto = sTexto + "OCUPACION                   :     " & !Ocupacion + "|"
            sTexto = sTexto + "FECHA INGRESO               :     " & Format(!fec_ingreso, "dd/mm/yyyy") + "|"
            sTexto = sTexto + "PERIODO QUE SE LIQUIDA      :     " & !Periodo + "|"
            sTexto = sTexto + "DIAS COMPUTABLES            :     " & !Base_Legal2 & "" & Trim(CStr(!Num_Dias_Computados)) & " DIAS " + "|"  '"D: LEG. 650 ART. 8 - " & Trim(CStr(!Num_Dias_Computados)) & " DIAS " + "|"
            'Plin "DIAS COMPUTABLES            :     Trim(CStr(!Num_Dias_Computados)) & " DIAS "    '"D: LEG. 650 ART. 8 - " & Trim(CStr(!Num_Dias_Computados)) & " DIAS "
            sTexto = sTexto + "REMUNERACION COMPUTABLE     :     " & "S/." & Format(!Total_Remuneracion, "###,###.00") + "|"
            sTexto = sTexto + "FECHA DE DEPOSITO           :     " & CStr(Fecha_Impresion) + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + Linea + "|"
''            fabrica = Left(!DES_FABRICA, 10)
''            If fabrica = "HILANDERIA" Then
''                fabrica = "HIALPESA"
''            Else
''                'fabrica = "COTTON BELL"
''                strSQL = "select NOM_FABRICA from tg_empresa where cod_fabrica ='" & Txtcod_Fabrica & "'"
''                fabrica = DevuelveCampo(strSQL, cCONNECT)
''            End If
            vcod_trabajador = UCase(Trim(!Cod_Trabajador))
            dTotal = 0
            Contador = 0
            aTotal = 0

            Det_Sal = "DETALLE DEL " & !Glosa_Sueldo & "         :     "
            Do While vcod_trabajador = UCase(Trim(!Cod_Trabajador))
                If !Tipo = "REMCOMP" Then
                    If dTotal = 0 Then
                        'Plin Det_Sal & Space(30) & !Concepto & Space(15 - Len(!Concepto)) & " S/." & Space(40 - Len(!Concepto & Space(15 - Len(!Concepto)) & " S/.") - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
                        'Plin Det_Sal & !Concepto & Space(45 - Len(!Concepto)) & " S/." & Space(40 - Len(!Concepto & Space(45 - Len(!Concepto)) & " S/.") - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
                        sTexto = sTexto + Det_Sal & Space(10) & Left(!concepto, 35) & Space(35 - Len(Left(!concepto, 35))) & " S/." & Space(50 - Len(!concepto & Space(25 - Len(Left(!concepto, 25))) & " S/.") - Len(Format(!importe, "###,###.00"))) & Format(!importe, "###,###.00") + "|"
                    Else
                        'Plin Space(30 + Len(Det_Sal)) & !Concepto & Space(40 - Len(!Concepto) - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
                        'Plin Space(5 + Len(Det_Sal)) & !Concepto & Space(40 - Len(!Concepto) - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
                         sTexto = sTexto + Space(10 + Len(Det_Sal)) & !concepto & Space(60 - Len(!concepto) - Len(Format(!importe, "###,###.00"))) & Format(!importe, "###,###.00") + "|"
                    End If
                    dTotal = dTotal + !importe

                ElseIf !Tipo = "ADICION" Then

                             'If dTotal = 0 Then
                               ' Plin Det_Sal & Space(10) & !concepto & Space(35 - Len(!concepto)) & " S/." & Space(50 - Len(!concepto & Space(35 - Len(!concepto)) & " S/.") - Len(Format(!importe, "###,###.00;(###,###.00)"))) & Format(!importe, "###,###.00;(###,###.00)")
                              'Else
                                'Plin Space(10 + Len(Det_Sal)) & !concepto & Space(60 - Len(!concepto) - Len(Format(!importe, "###,###.00;(###,###.00)"))) & Format(!importe, "###,###.00;(###,###.00)")
                              'End If
                             concepto = !concepto
                             dtotalAdic = dtotalAdic + !importe
                              'dTotal = dTotal + !Importe
                               'End If

                Else

                    If Contador = 0 Then
                        sTexto = sTexto + LineaT + "|"
                        sTexto = sTexto + Space(104 - Len(Format(dTotal, "###,###.00"))) & Format(dTotal, "###,###.00") + "|"
                        sTexto = sTexto + LineaT + "|"
                        sTexto = sTexto + "|"
                        sTexto = sTexto + "DEPOSITARIO                 :     " & UCase(!nom_banco) + "|"
                        sTexto = sTexto + "MONEDA                      :     " & UCase(!nom_moneda_deposito) + "|"
                        sTexto = sTexto + Linea + "|"
                        sTexto = sTexto + "|"
                        LineaD = "CAL. COMPESACION " & "( ( " & Format(dTotal, "###,###.00") & " / 12" & ") X 6 ) X ( " & CInt(CStr(!Num_Dias_Computados)) & " / " & Trim(CStr(!Dias_Periodo)) & " DIAS )"
                        sTexto = sTexto + LineaD & Space(80 - Len(LineaD)) & "S/." & Space(21 - Len(Format(!Deposito_Soles_Calculo_Original, "###,###.00"))) & Format(!Deposito_Soles_Calculo_Original, "###,###.00") + "|"
                        sTexto = sTexto + "|"
                        sTexto = sTexto + "|"
                        sTexto = sTexto + "CONCEPTOS ADICIONALES(" & CInt(CStr(!Num_Dias_Trabajados_CTS_Anterior_No_Pagada)) & " DIAS)" + "|"
                        
                        If !Imp_Interes_Moneda_CTS > 0 Then
                            LineaD = "INTERES GENERADO"
                            sTexto = sTexto + LineaD & Space(80 - Len(LineaD)) & "S/." & Space(21 - Len(Format(!Imp_Interes_Moneda_CTS, "###,###.00"))) & Format(!Imp_Interes_Moneda_CTS, "###,###.00") + "|"
                            sTexto = sTexto + LineaT + "|"
                            sLinea = "                                                                                S/."
            
                            sTexto = sTexto + sLinea & Space(21 - Len(Format(gTotal + !Imp_Interes_Moneda_CTS, "###,###.00"))) & Format(gTotal + !Imp_Interes_Moneda_CTS, "###,###.00") + "|"
                            sTexto = sTexto + LineaT + "|"
                        Else
                            sTexto = sTexto + "|"
                        End If
                    End If


                    sTexto = sTexto + !concepto & Space(40 + Len(Det_Sal)) & Space(60 - Len(!concepto) - Len(Format(!importe, "###,###.00"))) & Format(!importe, "###,###.00") + "|"
                    aTotal = aTotal + !importe
                    Contador = Contador + 1
                End If
                .MoveNext
                If .EOF Then Exit Do
            Loop
            .MovePrevious


            If Contador = 0 Then

                sTexto = sTexto + LineaT + "|"
                sLinea = "                                                                                S/."

                sTexto = sTexto + sLinea & Space(21 - Len(Format(dTotal, "###,###.00"))) & Format(dTotal, "###,###.00") + "|"
                sTexto = sTexto + LineaT + "|"
                sTexto = sTexto + "|"
                sTexto = sTexto + "DEPOSITARIO                 :     " & UCase(!nom_banco) + "|"
                sTexto = sTexto + "MONEDA                      :     " & "NUEVOS SOLES" + "|"
                sTexto = sTexto + Linea + "|"
                sTexto = sTexto + "|"
                LineaD = "CAL. COMPENSACION " & "( ( " & Format(dTotal, "###,###.00") & " / 12" & ") X 6 ) X ( " & CInt(CStr(!Num_Dias_Computados)) & " / " & Trim(CStr(!Dias_Periodo)) & " DIAS )"
                sTexto = sTexto + LineaD & Space(80 - Len(LineaD)) & "S/." & Space(21 - Len(Format(!Deposito_Soles_Calculo_Original, "###,###.00"))) & Format(!Deposito_Soles_Calculo_Original, "###,###.00") + "|"

                If dtotalAdic <> 0 Then
'                              If dTotal = 0 Then
'                                Plin Det_Sal & Space10) & !Concepto & Space(35 - Len(!Concepto)) & " S/." & Space(50 - Len(!Concepto & Space(35 - Len(!Concepto)) & " S/.") - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
'                              Else
'                                Plin Space(10 + Len(Det_Sal)) & !Concepto & Space(60 - Len(!Concepto) - Len(Format(!Importe, "###,###.00"))) & Format(!Importe, "###,###.00")
'                              End If
                    sTexto = sTexto + concepto & Space(10 + Len(Det_Sal)) & Space(57 - Len(concepto) - Len(Format(dtotalAdic, "###,###.00"))) & Space(3) & Format(dtotalAdic, "###,###.00;(###,###.00)") + "|"
                    gTotal = !Deposito_Print + dtotalAdic
                    sTexto = sTexto + LineaT + "|"
                    sLinea = "                                                                                S/."
                    sTexto = sTexto + sLinea & Space(21 - Len(Format(gTotal, "###,###.00;(###,###.00)"))) & Format(gTotal, "###,###.00;(###,###.00)") + "|"
                    sTexto = sTexto + LineaT + "|"
                    dtotalAdic = 0
                Else
                 gTotal = !Deposito_Print
                End If
                
                If !Imp_Interes_Moneda_CTS > 0 Then
                    LineaD = "INTERES GENERADO"
                    sTexto = sTexto + LineaD & Space(80 - Len(LineaD)) & "   " & Space(21 - Len(Format(!Imp_Interes_Moneda_CTS, "###,###.00"))) & Format(!Imp_Interes_Moneda_CTS, "###,###.00") + "|"
                    sTexto = sTexto + LineaT + "|"
                    sLinea = "                                                                                S/."
    
                    sTexto = sTexto + sLinea & Space(21 - Len(Format(gTotal + !Imp_Interes_Moneda_CTS, "###,###.00"))) & Format(gTotal + !Imp_Interes_Moneda_CTS, "###,###.00") + "|"
                    sTexto = sTexto + LineaT + "|"
                Else
                    sTexto = sTexto + "|"
                End If
                
                If !Imp_Ret_Judicial > 0 Then
                    LineaD = "RETENCIÓN JUDICIAL"
                    sTexto = sTexto + LineaD & Space(80 - Len(LineaD)) & "   " & Space(21 - Len(Format(!Imp_Ret_Judicial, "###,###.00"))) & Format(!Imp_Ret_Judicial, "###,###.00") + "|"
                    sTexto = sTexto + LineaT + "|"
                    sLinea = "                                                                                S/."
    
                    sTexto = sTexto + sLinea & Space(21 - Len(Format(!Deposito_Print, "###,###.00"))) & Format(!Deposito_Print, "###,###.00") + "|"
                    sTexto = sTexto + LineaT + "|"
                    gTotal = !Deposito_Print
                Else
                    sTexto = sTexto + "|"
                    sTexto = sTexto + "|"
                    sTexto = sTexto + "|"
                End If
                
            Else
                sTexto = sTexto + LineaT + "|"
                sTexto = sTexto + Space(104 - Len(Format(!Deposito_Soles, "###,###.00"))) & Format(!Deposito_Soles, "###,###.00") + "|"
                gTotal = !Deposito_Print
                'Plin Space(104 - Len(Format(aTotal + !Deposito_Soles_Calculo_Original, "###,###.00"))) & Format(aTotal + !Deposito_Soles_Calculo_Original, "###,###.00")
                'gTotal = aTotal + !Deposito_Soles_Calculo_Original
            End If

            gTotal = gTotal + !Imp_Interes_Moneda_CTS

            sTexto = sTexto + "|"
            sTexto = sTexto + "|"
            'Plin "T/C :" & Format(!Tip_Cambio, "##.000") & Space(10) & "USD $  " & !Deposito_Moneda_Cts
            sTexto = sTexto + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + "DECLARO HABER RECIBIDO DE " & UCase(!DES_FABRICA) & " LA SUMA DE " & !simbolo_moneda & " " & Format(gTotal, "###,###.00") & " POR CONCEPTO DE MI COMPENSACION POR TIEMPO" + "|"
            sTexto = sTexto + "DE SERVICIOS SEGUN LIQUIDACION QUE SE DETALLA LA MISMA QUE HA SIDO DEPOSITADA DE ACUERDO A  MI SOLICITUD" + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + "|"
            sTexto = sTexto + Space(90) & "LIMA  " & CStr(Fecha_Impresion) + "|"
''            Plin ""
''            Plin ""
''            Plin "                  --------------------                    --------------------                 "
''            Plin "                      P/" & fabrica & "                      " & Trim(!Nombre)
''

            Set oo = CreateObject("excel.application")
            oo.Visible = False
            oo.Workbooks.Open vRuta & "\RptComprobanteCtsPDF.xltm"
            oo.DisplayAlerts = False
            oo.Run "Reporte", sTexto, CStr(!nro_docide), IIf(Right(Trim(!AnoMes_InicioPromedios), 2) = "05", "MAY_OCT", "NOV_ABR"), Left(Trim(!AnoMes_InicioPromedios), 4), vemp, cCONNECT
        
            Set oo = Nothing


            .MoveNext

            If Rs.EOF Then Exit Do

        Loop

    End With

    Screen.MousePointer = vbDefault
    
    MsgBox "Proceso Culminado Satisfactoriamente", vbInformation, "AVISO"

    Me.FrmImpresionComprobante.Visible = False
    'cmb_Estableci = ""
    Call CARGA_COMBOS

    Exit Sub

ErrorImpresion:

    Screen.MousePointer = vbDefault
    ErrorHandler err, "Impresion CTS-PDF"

End Sub


Private Sub txtPeriodo_Cod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call Busca_Opcion("Num_Corre_Cts", "convert(varchar,Fec_Inicio_Periodo,103) + ' AL '  + convert(varchar,Fec_Fin_Periodo,103) ", " Rh_Cabecera_CTS Where Cod_Fabrica = '" & Txtcod_Fabrica & "' and Tipo_Planilla = '" & txtTipo_Cod & "' and ", txtPeriodo_Cod, txtPeriodo_Des, 1, Me)
    SoloNumeros txtPeriodo_Cod, KeyAscii, False, 0, 3
End Sub

Private Sub txtPeriodo_Cod_LostFocus()
    If txtPeriodo_Cod = "" Then txtPeriodo_Cod = 0
End Sub

Private Sub txtPeriodo_Des_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call Busca_Opcion("Num_Corre_Cts", "convert(varchar,Fec_Inicio_Periodo,103) + ' AL '  + convert(varchar,Fec_Fin_Periodo,103) ", " Rh_Cabecera_CTS Where Cod_Fabrica = '" & Txtcod_Fabrica & "' and Tipo_Planilla = '" & txtTipo_Cod & "' and ", txtPeriodo_Cod, txtPeriodo_Des, 2, Me)
End Sub

Private Sub txtTipo_Cod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_Opcion("Tip_Trabajador", "Des_Trabajador", "TG_TipOpe Where ", txtTipo_Cod, txtTipo_Des, 1, Me)
        TxtTip_Trabajador = txtTipo_Cod
    End If

End Sub

Private Sub txtTipo_Des_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_Opcion("Tip_Trabajador", "Des_Trabajador", "TG_TipOpe Where ", txtTipo_Cod, txtTipo_Des, 2, Me)
        TxtTip_Trabajador = txtTipo_Cod
    End If
End Sub

Sub DetalleCTS()

    On Error GoTo ErrorImpresion

    Dim oo As Object

    If GridEX1.RowCount = 0 Then Exit Sub

    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open App.Path & "\RptDetalleCTS.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", Txtcod_Fabrica, txtTipo_Cod, txtPeriodo_Cod, cCONNECT
    Set oo = Nothing

    Exit Sub

ErrorImpresion:

    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Public Sub CARGA_COMBOS()
    Dim strSQL As String
    strSQL = "SELECT cod_establecimiento + ' - ' + des_establecimiento FROM rh_establecimientos WHERE cod_fabrica = '" & Trim(Me.Txtcod_Fabrica.Text) & "'"
    Call LlenaCombo(Me.cmb_Estableci, strSQL, cCONNECT)
End Sub
