VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Show_cttaPersonal_ValMasivo 
   Caption         =   "Impresión Masiva Vales"
   ClientHeight    =   9105
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8445
   LinkTopic       =   "Form1"
   ScaleHeight     =   9105
   ScaleWidth      =   8445
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker dtpFecImpresion 
      Height          =   300
      Left            =   1440
      TabIndex        =   8
      Top             =   1530
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   529
      _Version        =   393216
      Format          =   136183809
      CurrentDate     =   43987
   End
   Begin VB.CommandButton cmdimprimir 
      Caption         =   "Imprimir"
      Height          =   300
      Left            =   5640
      TabIndex        =   27
      Top             =   8760
      Width           =   1575
   End
   Begin VB.TextBox Txt_Tipo 
      Height          =   285
      Left            =   4845
      TabIndex        =   2
      Top             =   150
      Width           =   450
   End
   Begin VB.TextBox Txt_Planilla 
      Height          =   285
      Left            =   5310
      TabIndex        =   3
      Top             =   150
      Width           =   1290
   End
   Begin VB.CheckBox chkTodos 
      Caption         =   "Marcar Todos"
      Height          =   255
      Left            =   6735
      TabIndex        =   25
      Top             =   2745
      Value           =   1  'Checked
      Width           =   1455
   End
   Begin VB.Frame Fra_Periodo_Mensual 
      Height          =   855
      Left            =   120
      TabIndex        =   20
      Top             =   1890
      Width           =   8160
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1920
         TabIndex        =   21
         Top             =   300
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "MMMMyyyy"
         Format          =   136183811
         CurrentDate     =   38762
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes Aplicacion"
         Height          =   195
         Left            =   90
         TabIndex        =   22
         Top             =   360
         Width           =   1410
      End
   End
   Begin VB.Frame fraSemana 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   120
      TabIndex        =   14
      Top             =   1920
      Width           =   7245
      Begin VB.TextBox txtAnhioSem 
         Height          =   285
         Left            =   1935
         TabIndex        =   16
         Top             =   225
         Width           =   690
      End
      Begin VB.TextBox txtSemana 
         Height          =   300
         Left            =   3480
         TabIndex        =   15
         Top             =   225
         Width           =   570
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   75
         TabIndex        =   19
         Top             =   285
         Width           =   330
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Semana :"
         Height          =   195
         Left            =   2760
         TabIndex        =   18
         Top             =   285
         Width           =   675
      End
      Begin VB.Label lblFecha 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   240
         Left            =   4080
         TabIndex        =   17
         Top             =   270
         Width           =   3075
      End
   End
   Begin VB.ComboBox Cbo_Motivo_Prestamo 
      Height          =   315
      Left            =   1440
      TabIndex        =   6
      Top             =   1035
      Width           =   1935
   End
   Begin VB.ComboBox CbEstablecimiento 
      Height          =   315
      Left            =   4845
      TabIndex        =   7
      Top             =   1035
      Width           =   1770
   End
   Begin VB.TextBox Txtcod_Fabrica 
      Height          =   285
      Left            =   1440
      MaxLength       =   3
      TabIndex        =   0
      Top             =   135
      Width           =   465
   End
   Begin VB.TextBox TxtNom_Fabrica 
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Top             =   135
      Width           =   1485
   End
   Begin VB.TextBox TxtDes_Area 
      Height          =   285
      Left            =   2400
      TabIndex        =   5
      Top             =   600
      Width           =   4200
   End
   Begin VB.TextBox Txtcod_Area 
      Height          =   285
      Left            =   1440
      TabIndex        =   4
      Top             =   600
      Width           =   975
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5655
      Left            =   120
      TabIndex        =   23
      Top             =   3000
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   9975
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Show_cttaPersonal_ValMasivo.frx":0000
      Column(2)       =   "Frm_Show_cttaPersonal_ValMasivo.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Show_cttaPersonal_ValMasivo.frx":016C
      FormatStyle(2)  =   "Frm_Show_cttaPersonal_ValMasivo.frx":02A4
      FormatStyle(3)  =   "Frm_Show_cttaPersonal_ValMasivo.frx":0354
      FormatStyle(4)  =   "Frm_Show_cttaPersonal_ValMasivo.frx":0408
      FormatStyle(5)  =   "Frm_Show_cttaPersonal_ValMasivo.frx":04E0
      FormatStyle(6)  =   "Frm_Show_cttaPersonal_ValMasivo.frx":0598
      ImageCount      =   0
      PrinterProperties=   "Frm_Show_cttaPersonal_ValMasivo.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1620
      Left            =   6645
      TabIndex        =   24
      Top             =   0
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   2858
      Custom          =   $"Frm_Show_cttaPersonal_ValMasivo.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1600
      ControlHeigth   =   490
      ControlSeparator=   60
   End
   Begin VB.Label Label5 
      Caption         =   "Fecha Impresión"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Fabrica:"
      Height          =   195
      Left            =   120
      TabIndex        =   26
      Top             =   120
      Width           =   570
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      Caption         =   "Motivo Prestamo :"
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   1065
      Width           =   1395
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      Caption         =   "Establecimiento :"
      Height          =   195
      Left            =   3540
      TabIndex        =   12
      Top             =   1065
      Width           =   1200
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Area:"
      Height          =   195
      Left            =   120
      TabIndex        =   11
      Top             =   600
      Width           =   375
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Trabajador:"
      Height          =   195
      Left            =   3630
      TabIndex        =   10
      Top             =   165
      Width           =   1170
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Fabrica:"
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   -240
      Width           =   570
   End
End
Attribute VB_Name = "Frm_Show_cttaPersonal_ValMasivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String
Public Descripcion As String

Private Sub chkTodos_Click()
Dim i As Integer

If Me.chkTodos.Value = 1 Then
    For i = 1 To GridEX1.ADORecordset.RecordCount
    
        GridEX1.Row = i
        GridEX1.Value(GridEX1.Columns("Sel").Index) = -1
    
    Next
    
 Else
 
     For i = 1 To GridEX1.ADORecordset.RecordCount
    
        GridEX1.Row = i
        GridEX1.Value(GridEX1.Columns("Sel").Index) = 0
    
    Next
 
 
 End If

    Configura_Grilla

End Sub

Private Sub cmdimprimir_Click()
On Error GoTo Fin

Dim oo As Object, vRutaLogo As Variant
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\Rpt_Reporte_ListaValeMasivo.XLT"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Number
End Sub


Private Sub Form_Load()
Fill_Prestamo
Fill_Establecimiento
DTPicker1.Value = Date
dtpFecImpresion.Value = Date
End Sub
Private Sub Fill_Prestamo()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Cod_Motivo,Descripcion from Rh_Motivo_Prestamo"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Motivo_Prestamo.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Motivo_Prestamo.AddItem !Cod_Motivo & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Motivo_Prestamo.ListCount > 0 Then Cbo_Motivo_Prestamo.ListIndex = 0
    Set rstAux = Nothing
End Sub
Private Sub Fill_Establecimiento()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Cod_Establecimiento,Des_Establecimiento from Rh_Establecimientos"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    CbEstablecimiento.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            CbEstablecimiento.AddItem !Cod_Establecimiento & " " & !Des_Establecimiento
            .MoveNext
        Loop
        .Close
    End With
    If CbEstablecimiento.ListCount > 0 Then CbEstablecimiento.ListIndex = 1
    Set rstAux = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim strSQL As String
    Select Case ActionName
            Case "BUSCAR"
                Call BUSCAR
            Case "IMPRIMIR"
                If MsgBox("¿Desea imprimir los elementos seleccionados?", vbQuestion + vbYesNo, "Pregunta") = vbYes Then
                    Call Imprimir_Masivo
                End If
            Case "SALIR"
                Unload Me
    End Select
End Sub
Private Sub Imprimir_Masivo()
On Error GoTo errx

Dim strSQL As String
Dim i As Integer
Dim Fila As Integer
Dim sCodFabrica As String, sCodTrabajador As String, sSec As String, dMontoPrestamo As Double


Fila = GridEX1.Row

For i = 1 To GridEX1.ADORecordset.RecordCount

        GridEX1.Row = i
        If GridEX1.Value(GridEX1.Columns("Sel").Index) = -1 Then
            sCodFabrica = GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index)
            sCodTrabajador = GridEX1.Value(GridEX1.Columns("CODIGO").Index)
            sSec = GridEX1.Value(GridEX1.Columns("SEC").Index)
            dMontoPrestamo = GridEX1.Value(GridEX1.Columns("MONTO_PRESTAMO").Index)
        
            Call ValeMasivo(sCodFabrica, sCodTrabajador, sSec, dMontoPrestamo)
            'MsgBox "COD_TRABAJADOR " + CStr(sCodTrabajador) + " SEC " + CStr(sSec) + " MONTO " + CStr(dMontoPrestamo)
            

        End If
Next

MsgBox "Proceso Terminado", vbInformation, "Mensaje"
GridEX1.Redraw = True
GridEX1.Row = Fila

Exit Sub
errx:
    errores err.Number
End Sub
Private Sub ValeMasivo(sCod_fabrica As String, sCod_Trabajador As String, sSec As String, dMontoPrestado As Double)
On Error GoTo ErrorImpresion
Dim rsVale As ADODB.Recordset
Dim oo As Object
Dim estado As String
Dim sRuta_Logo As String
    
    sRuta_Logo = DevuelveCampo("SELECT RUTA_LOGO = ISNULL(RUTA_LOGO,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\VoucherPrestamoMasivo.XLT"
  
    
    strSQL = "Rh_Sm_Muestra_Voucher_Personal '" & sCod_fabrica & "','" & Left(sCod_Trabajador, 1) & "','" & Right(sCod_Trabajador, 4) & "','" & sSec & "','" & dtpFecImpresion.Value & "'"
             
    Set rsVale = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", rsVale, letra(dMontoPrestado)
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Private Sub Configura_Grilla()

GridEX1.Columns("Sel").Width = 300
GridEX1.Columns("Sel").ColumnType = jgexCheckBox
GridEX1.Columns("Sel").Visible = True
GridEX1.Columns("Sel").EditType = jgexEditCheckBox

GridEX1.Columns("Cod_Fabrica").Width = 0
      
GridEX1.Columns("Codigo").Width = 800
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Apellidos_Nombres").Width = 2500
GridEX1.Columns("Apellidos_Nombres").Caption = "Apellidos y Nombres"
GridEX1.Columns("Apellidos_Nombres").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Sec").Width = 500
GridEX1.Columns("Sec").Caption = "Sec"
GridEX1.Columns("Sec").HeaderAlignment = jgexAlignCenter
    
GridEX1.Columns("Monto_Prestamo").Width = 1000
GridEX1.Columns("Monto_Prestamo").Caption = "Prestamo"
GridEX1.Columns("Monto_Prestamo").HeaderAlignment = jgexAlignCenter



GridEX1.Columns("Status").Width = 800
GridEX1.Columns("Status").Caption = "Status"
GridEX1.Columns("Status").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Motivo").Width = 1200
GridEX1.Columns("Motivo").Caption = "Motivo"
GridEX1.Columns("Motivo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Cod_Motivo").Width = 300
GridEX1.Columns("Cod_Motivo").Caption = "Cod Motivo"
GridEX1.Columns("Cod_Motivo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Ano_Mes_Inicio_Pago").Width = 600
GridEX1.Columns("Ano_Mes_Inicio_Pago").Caption = "Periodo"
GridEX1.Columns("Ano_Mes_Inicio_Pago").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Sec").Width = 0

End Sub
Private Sub BUSCAR()
Dim strSQL As String
On Error GoTo Fin
Dim sCod_fabrica As String
Dim SANO As String
Dim SMES As String

SANO = Format(DTPicker1, "yyyy")
SMES = Format(DTPicker1, "mm")


If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
    SMES = txtSemana
    SANO = txtAnhioSem
End If

strSQL = "Rh_Sm_Muestra_Ctta_Personal_ImprimeMasivo '" & vusu & "','" & Txtcod_Fabrica & "','" & Me.Txt_Tipo & "','" & Left(CbEstablecimiento, 2) & "','" & Left(Cbo_Motivo_Prestamo, 3) & "','" & SANO + SMES & "','" & Txtcod_Area.Text & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.SetFocus

Call Configura_Grilla
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Select Case ColIndex
        Case Is = GridEX1.Columns("Sel").Index
           Cancel = False
        Case Else
           Cancel = True
     End Select
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If

End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        
        If UCase(Trim(Txt_Tipo)) = "O" Then
            fraSemana.Visible = True
            Fra_Periodo_Mensual.Visible = False
        Else
            fraSemana.Visible = False
            Fra_Periodo_Mensual.Visible = True
        End If
        
        Txtcod_Area.SetFocus
        
        'If Txt_Tipo <> "" Then TxtTip_Trabajador.SetFocus
        'If Txt_Tipo <> "" Then Me.FunctButt1.SetFocus
    End If

End Sub
Public Sub BUSCA_CARGORRHH(Tipo As Integer)
On Error GoTo hand

    
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT RH_Des_Area_Grupo as 'Descripción' FROM  rh_cap_area_grupo WHERE RH_Cod_Area_Grupo LIKE '%" & Trim(Me.Txtcod_Area.Text) & "%'"
                    Me.TxtDes_Area.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT RH_Cod_Area_Grupo as 'Código', RH_Des_Area_Grupo as 'Descripción' FROM rh_cap_area_grupo WHERE RH_Des_Area_Grupo LIKE '%" & Trim(TxtDes_Area.Text) & "%' ORDER BY RH_Des_Area_Grupo"
                    Else
                        oTipo.sQuery = "SELECT RH_Cod_Area_Grupo as 'Código', RH_Des_Area_Grupo AS 'Descripción' FROM rh_cap_area_grupo where RH_Cod_Area_Grupo LIKE '%" & Txtcod_Area.Text & "%' ORDER BY RH_Des_Area_Grupo"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txtcod_Area = Trim(Codigo)
                        Me.TxtDes_Area = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
'                    If sopcion = 1 Then FunctButt1.SetFocus
'                    If sopcion = 2 Then TxtTip_Trabajador.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub
Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_planilla<>'H' and Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Tip_planilla<>'H' and Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where Tip_planilla<>'H' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
'                    If sopcion = 1 Then FunctButt1.SetFocus
'                    If sopcion = 2 Then TxtTip_Trabajador.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAnhioSem.Text) <> "" Then Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If

End Sub

Private Sub Txtcod_Area_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txtcod_Area.Text) = "" Then
            Call Me.BUSCA_CARGORRHH(3)
            
        Else
            Txtcod_Area.Text = Format(Trim(Txtcod_Area.Text), "000000")
            Call Me.BUSCA_CARGORRHH(1)
        End If
        
        Cbo_Motivo_Prestamo.SetFocus
        'If Txt_Tipo <> "" Then TxtTip_Trabajador.SetFocus
        'If Txt_Tipo <> "" Then Me.FunctButt1.SetFocus
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaFabrica 1
        Txt_Tipo.SetFocus
    End If
End Sub
Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_Empresa WHERE "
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

Private Sub TxtDes_Area_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.TxtDes_Area.Text) = "" Then
            Call Me.BUSCA_CARGORRHH(2)
        Else
            Call Me.BUSCA_CARGORRHH(1)
        End If
    End If
End Sub
Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtSemana.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub
