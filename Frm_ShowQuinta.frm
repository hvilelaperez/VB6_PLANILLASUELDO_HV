VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_ShowQuinta 
   Caption         =   "Resumen Retencion 5ta"
   ClientHeight    =   8205
   ClientLeft      =   90
   ClientTop       =   585
   ClientWidth     =   12060
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8205
   ScaleWidth      =   12060
   Begin VB.CheckBox chkTodas 
      Caption         =   "Selecionar Todas"
      Height          =   315
      Left            =   10320
      TabIndex        =   8
      Top             =   960
      Width           =   1665
   End
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12015
      Begin VB.TextBox txtTipo_Des 
         Height          =   285
         Left            =   3720
         TabIndex        =   3
         Top             =   315
         Width           =   2865
      End
      Begin VB.TextBox txtTipo_Cod 
         Height          =   285
         Left            =   3090
         MaxLength       =   3
         TabIndex        =   2
         Top             =   315
         Width           =   585
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   6885
         TabIndex        =   1
         Top             =   250
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"Frm_ShowQuinta.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker dtpAno 
         Height          =   300
         Left            =   720
         TabIndex        =   5
         Top             =   300
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   126025731
         CurrentDate     =   38671
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Ano"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   340
         Width           =   285
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Planilla :"
         Height          =   195
         Left            =   1800
         TabIndex        =   4
         Top             =   340
         Width           =   1170
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6735
      Left            =   0
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   1320
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   11880
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      HideSelection   =   2
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_ShowQuinta.frx":013E
      Column(2)       =   "Frm_ShowQuinta.frx":0206
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_ShowQuinta.frx":02AA
      FormatStyle(2)  =   "Frm_ShowQuinta.frx":03E2
      FormatStyle(3)  =   "Frm_ShowQuinta.frx":0492
      FormatStyle(4)  =   "Frm_ShowQuinta.frx":0546
      FormatStyle(5)  =   "Frm_ShowQuinta.frx":061E
      FormatStyle(6)  =   "Frm_ShowQuinta.frx":06D6
      ImageCount      =   0
      PrinterProperties=   "Frm_ShowQuinta.frx":07B6
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   7320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_ShowQuinta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, Descripcion As String
Dim eRs As ADODB.Recordset
Dim eCon As ADODB.Connection

Private Sub chkTodas_Click()
If GridEX1.RowCount > 0 Then
    Call selTodas
    Call configuragrilla
End If
End Sub
Private Sub configuragrilla()
    GridEX1.Columns("Sel").Width = 400
    GridEX1.Columns("Sel").Caption = "Sel"
    GridEX1.Columns("Sel").HeaderAlignment = jgexAlignCenter
       
    GridEX1.Columns("cod_Fabrica").Visible = False
    GridEX1.Columns("Tip_Trabajador").Width = 400
    GridEX1.Columns("Tip_Trabajador").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("Tip_Trabajador").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cod_Trabajador").Width = 705
    GridEX1.Columns("Cod_Trabajador").Caption = "Codigo"
    GridEX1.Columns("Cod_Trabajador").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("Cod_Trabajador").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("Nombre").Width = 3585
    GridEX1.Columns("Enero").Width = 975
    GridEX1.Columns("Enero").Format = "###,##0.00"
    GridEX1.Columns("Febrero").Width = 975
    GridEX1.Columns("Febrero").Format = "###,##0.00"
    GridEX1.Columns("Marzo").Width = 975
    GridEX1.Columns("Marzo").Format = "###,##0.00"
    GridEX1.Columns("Abril").Width = 975
    GridEX1.Columns("Abril").Format = "###,##0.00"
    GridEX1.Columns("Mayo").Width = 975
    GridEX1.Columns("Mayo").Format = "###,##0.00"
    GridEX1.Columns("Junio").Width = 975
    GridEX1.Columns("Junio").Format = "###,##0.00"
    GridEX1.Columns("Julio").Width = 975
    GridEX1.Columns("Julio").Format = "###,##0.00"
    GridEX1.Columns("Agosto").Width = 975
    GridEX1.Columns("Agosto").Format = "###,##0.00"
    GridEX1.Columns("Setiembre").Width = 975
    GridEX1.Columns("Setiembre").Format = "###,##0.00"
    GridEX1.Columns("Octubre").Width = 975
    GridEX1.Columns("Octubre").Format = "###,##0.00"
    GridEX1.Columns("Noviembre").Width = 975
    GridEX1.Columns("Noviembre").Format = "###,##0.00"
    GridEX1.Columns("Diciembre").Width = 975
    GridEX1.Columns("Diciembre").Format = "###,##0.00"
    GridEX1.Columns("Total").Width = 975
    GridEX1.Columns("Total").Format = "###,##0.00"
    
    GridEX1.Columns("Base_Ene").Width = 975
    GridEX1.Columns("Base_Ene").Format = "###,##0.00"
    GridEX1.Columns("Base_Feb").Width = 975
    GridEX1.Columns("Base_Feb").Format = "###,##0.00"
    GridEX1.Columns("Base_Mar").Width = 975
    GridEX1.Columns("Base_Mar").Format = "###,##0.00"
    GridEX1.Columns("Base_Abr").Width = 975
    GridEX1.Columns("Base_Abr").Format = "###,##0.00"
    GridEX1.Columns("Base_May").Width = 975
    GridEX1.Columns("Base_May").Format = "###,##0.00"
    GridEX1.Columns("Base_Jun").Width = 975
    GridEX1.Columns("Base_Jun").Format = "###,##0.00"
    GridEX1.Columns("Base_Jul").Width = 975
    GridEX1.Columns("Base_Jul").Format = "###,##0.00"
    GridEX1.Columns("Base_Ago").Width = 975
    GridEX1.Columns("Base_Ago").Format = "###,##0.00"
    GridEX1.Columns("Base_Sep").Width = 975
    GridEX1.Columns("Base_Sep").Format = "###,##0.00"
    GridEX1.Columns("Base_Oct").Width = 975
    GridEX1.Columns("Base_Oct").Format = "###,##0.00"
    GridEX1.Columns("Base_Nov").Width = 975
    GridEX1.Columns("Base_Nov").Format = "###,##0.00"
    GridEX1.Columns("Base_Dic").Width = 975
    GridEX1.Columns("Base_Dic").Format = "###,##0.00"
    GridEX1.Columns("Total_Base").Width = 975
    GridEX1.Columns("Total_Base").Format = "###,##0.00"
    
    GridEX1.Columns("Sel").ColumnType = jgexCheckBox
    GridEX1.Columns("Sel").EditType = jgexEditCheckBox
    GridEX1.AllowEdit = True
End Sub

Private Sub selTodas()
    On Error GoTo SALTO_ERROR
    
    Dim oRs As New Recordset
    Dim blSW As Boolean
    
    Me.GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    oRs.MoveFirst
    Do While Not oRs.EOF
        oRs.Fields("SEL").Value = CBool(chkTodas.Value)
        oRs.MoveNext
    Loop
    
    Set GridEX1.ADORecordset = oRs
    
    Exit Sub
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub
Private Sub Form_Load()
  On Error Resume Next
  dtpAno.Value = Date
End Sub
Private Function conceptosSelc() As String
 Dim sCodigo  As String
 Dim sDescripcion  As String
 
 Dim oRs As New ADODB.Recordset
    GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("SEL").Value) = True Then
                sCodigo = sCodigo + "," + Right(Trim(oRs.Fields("Cod_Trabajador").Value), 4)
        End If
        oRs.MoveNext
    Loop
    conceptosSelc = sCodigo 'Right(sCodigo, Len(sCodigo) - 1)
    
End Function
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName

Case "BUSCAR"
  Buscar
Case "IMPRIMIR"
  Reporte
Case "Imprimir Cert. 5ta"
          '°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
          '25/01/2017 Ernesto Mariños Mendoza
          '° Motivo : Imprimir LOS CERTIFICADOS DE RENTA DE QUINTA
          If GridEX1.RowCount > 2 Then
                Call Imprimir_Certificados_QuintaCategoria(Year(dtpAno), Trim(txtTipo_Cod.Text))
          End If
         ''°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°°
Case "SALIR"
  Unload Me
End Select

End Sub

Sub Buscar()

Dim SSQL As String

On Error GoTo Fin

SSQL = "rh_muestra_retencion_quinta_categoria_hialpesa '" & Format(dtpAno, "yyyy") & "','" & txtTipo_Cod & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(SSQL, cCONNECT)

Call configuragrilla
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Reporte()
On Error GoTo Fin
Dim oo As Object, sDesEmpresa As String
    
    If GridEX1.RowCount = 0 Then Exit Sub
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open App.Path & "\RptResumenQuinta.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    'RMP 10/06/2010
    sDesEmpresa = "SELECT Des_Empresa FROM Seguridad.dbo.SEG_EMPRESAS " & _
                  "WHERE Cod_Empresa = '" & vemp & "'"
    sDesEmpresa = DevuelveCampo(sDesEmpresa, cCONNECT)
    oo.Run "REPORTE", GridEX1.ADORecordset, " Ano " & Format(dtpAno, "yyyy") & _
           "  Planilla de   " & txtTipo_Des, sDesEmpresa '"HIALPESA"
    Set oo = Nothing
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
    
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If ColIndex = GridEX1.Columns("Sel").Index Then
       Cancel = False
    Else
       Cancel = True
    End If
End Sub

Private Sub txtTipo_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Tip_Planilla", "Descripcion", "Rh_Tipo_Planilla Where ", txtTipo_Cod, txtTipo_Des, 1, Me)
End Sub

Private Sub txtTipo_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Tip_Planilla", "Descripcion", "Rh_Tipo_Planilla Where ", txtTipo_Cod, txtTipo_Des, 1, Me)
End Sub

Public Sub Imprimir_Certificados_QuintaCategoria(ByVal Anno As String, ByVal Ttrabajador As String)

Dim SSQL As String
Dim F As Integer
    
Dim ObjExcel As Object
Dim Libro As Object
Dim Hoja As Object
Dim NombreHoja As String

Dim i As Double

Dim SQL As String
Dim ObjField As Variant
Dim Var As String

Dim Rango As String
Dim Valor As Double

Dim Rango2 As String
Dim Valor2 As Double

Dim Rango3 As String
Dim Valor3 As Double
Dim Rango4 As String
Dim Valor4 As Double
Dim Rango5 As String
Dim Valor5 As Double
Dim codigos As String

    codigos = conceptosSelc
    
    If Trim(codigos) = "" Then
        Call MsgBox("Selecione los trabajadores", vbInformation, "Mensaje")
        Exit Sub
    End If
       

    Set Libro = Nothing
    'Crear el Objeto para abrir archivos EXCEL
    Set ObjExcel = CreateObject("Excel.Application")
    ObjExcel.Visible = False
            
    'Creamos un nuevo libro
    Set Libro = ObjExcel.Workbooks.Add
    Set Hoja = Libro.Sheets(1)
    Libro.Sheets(1).Select
    Libro.Sheets(1).Name = "Hoja1" 'NombreHoja
            
    SSQL = "Exec rh_muestra_retencion_quinta_categoria_Reporte '" & Anno & "','" & Ttrabajador & "','" & codigos & "'"
    Set eRs = CargarRecordSetDesconectado(SSQL, cCONNECT)
    With Hoja
            
        .cells.Clear
        '°° Ancho de Columnas
        '*ObjExcel.Columns("A").ColumnWidth = 77.71 '83.29
        ObjExcel.Columns("A").ColumnWidth = 13.29
        ObjExcel.Columns("B").ColumnWidth = 8.57
        ObjExcel.Columns("C").ColumnWidth = 50.43
        ObjExcel.Columns("D").ColumnWidth = 7.14
        ObjExcel.Columns("E").ColumnWidth = 9.57
        ObjExcel.Columns("F").ColumnWidth = 17.86
            'formatos
            'ObjExcel.Columns("A:E").NumberFormat = "@"
            'ObjExcel.Columns("F:F").NumberFormat = "#,##0"
            '.Cells(I, 1).Font.Size = 14                            ' tamaño de letra
            ObjExcel.Range("A1:F5000").Font.Size = "11"                ' Tamaño de Letra
            ObjExcel.Range("A1:F5000").Font.Name = "Arial"             ' Tipo de Letra
            'ObjExcel.Range("A2:A2").Font.fontStyle = "Negrita"      ' Estilo de la Letra
            
              eRs.MoveLast
              eRs.MoveFirst
              
             ObjExcel.Columns(6).Select
             'ObjExcel.selection.NumberFormat = "#,##0.00"
             ObjExcel.Selection.NumberFormat = "_ $ * #,##0.00_ ;_ $ * -#,##0.00_ ;_ $ * ""-""??_ ;_ @_ "
             
            'ObjExcel.WindowState = xlMinimized 'xlMinimized
            ObjExcel.DisplayAlerts = False
            
            'ObjExcel.WindowState = xlMinimized
            'windows(1).DisplayHeadings = False
            'ObjExcel.DisplayGridlines = False
            
            
        Do While Not eRs.EOF
             'Parte 1 CABECERA 1
                                          
             .cells(1 + i, 1) = eRs!Titulo    '2
             Valor = 1 + i
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).HorizontalAlignment = xlCenter
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             ObjExcel.Range(Rango).Font.Size = "14"
             
             
             Rango2 = "A" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             
                                       
             Valor = 2 + i                   '3
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).HorizontalAlignment = xlCenter
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             .cells(2 + i, 1) = eRs!Titulo1
             
             Rango2 = "A" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             
             
             Valor = 3 + i                    '4
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).HorizontalAlignment = xlCenter
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             .cells(3 + i, 1) = eRs!Titulo2
             
             Rango2 = "A" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
         
             'Parte 2 SEGUNDO PARRAFO DE CABECERA
             Valor2 = 6 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             ObjExcel.Selection.HorizontalAlignment = xlDistributed
             .cells(6 + i, 1) = eRs!Subtitu1    '7
             
             Valor2 = 7 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             ObjExcel.Selection.HorizontalAlignment = xlDistributed
             .cells(7 + i, 1) = eRs!Subtitu2    '8
             
             Valor2 = 8 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             .cells(8 + i, 1) = eRs!Subtitu3    '9
             
            'Parte 3 TITULO DEL TERCER PARRAFO DE CABECERA
             Valor2 = 10 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
             Valor = 10 + i                     '11
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).HorizontalAlignment = xlCenter
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             ObjExcel.Range(Rango).Font.Underline = True
            .cells(10 + i, 1) = Trim(eRs!Certifica_txt)
            
                    'TERCER PARRAFO DE CABECERA
             Valor2 = 12 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":B" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
            .cells(12 + i, 1) = eRs!Certifica_txt1      '13
            
            Rango3 = "C" + Trim(Str(Valor2)) + ":C" + Trim(Str(Valor2))
            ObjExcel.Range(Rango3).Font.fontStyle = "Negrita"
            .cells(12 + i, 3) = eRs!NomTrabajador       '13
            .cells(12 + i, 4) = eRs!Certifica_txt1B     '13
            
            Rango3 = "E" + Trim(Str(Valor2)) + ":E" + Trim(Str(Valor2))
            ObjExcel.Range(Rango3).Font.fontStyle = "Negrita"
            .cells(12 + i, 5) = eRs!nro_docide          '13
            .cells(12 + i, 6) = eRs!Certifica_txt1C     '13
            
            
             Valor2 = 13 + i
             '*Rango2 = "A" + Trim(Str(Valor2)) + ":B" + Trim(Str(Valor2))
             '*ObjExcel.Range(Rango2).Select
             '*ObjExcel.Selection.MergeCells = True
            .cells(13 + i, 1) = eRs!Certifica_txt2      '14
            
            
            Rango3 = "B" + Trim(Str(Valor2)) + ":B" + Trim(Str(Valor2))
            ObjExcel.Range(Rango3).Font.fontStyle = "Negrita"
            ObjExcel.Range(Rango3).HorizontalAlignment = xlRight
            .cells(13 + i, 2) = "'" & Format(eRs!ImpTotalRetenido, "#,##0.00") '14
             
             Rango2 = "C" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
            .cells(13 + i, 3) = eRs!Certifica_txt2B      '14
            
             Valor2 = 14 + i
             Rango2 = "A" + Trim(Str(Valor2)) + ":F" + Trim(Str(Valor2))
             ObjExcel.Range(Rango2).Select
             ObjExcel.Selection.MergeCells = True
            .cells(14 + i, 1) = eRs!Certifica_txt3      '15
            
            'Parte 4 CUERPO RENTA BRUTA
             Valor = 16 + i                             '17
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(16 + i, 1) = eRs!RentaBruta_txt
            
            .cells(17 + i, 1) = eRs!RentaBruta_txt1     '18
            .cells(17 + i, 6) = eRs!Sueldos
             
            .cells(18 + i, 1) = eRs!RentaBruta_txt2     '19
            .cells(18 + i, 6) = eRs!PartiUtil
                                    
            .cells(19 + i, 1) = eRs!RentaBruta_txt3    '20
            .cells(19 + i, 6) = eRs!IngIndependiente
                ' RENTA BRUTA
            .cells(21 + i, 1) = eRs!TotalRentaBruta_txt '23
            .cells(21 + i, 6) = eRs!TotalRentBruta
            
            
            'Parte 5   DEDUCCIÓN
             Valor = 23 + i                             '25
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(23 + i, 1) = eRs!Deduccion_txt
            
            .cells(24 + i, 1) = eRs!UIT_txt             '26
            .cells(24 + i, 6) = eRs!DeducRentaQuinta
            
            'Parte 6 RENTA NETA
             Valor = 26 + i                             '28
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
             .cells(26 + i, 1) = eRs!RentaNeta_txt
             .cells(26 + i, 6) = eRs!RentaNeta
             
            'Parte 7 IMPUESTO A LA RENTA
             Valor = 28 + i                            '30
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(28 + i, 1) = eRs!ImpuestoRenta_txt
            
            Rango = "F" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
            ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(28 + i, 6) = eRs!ImpRenta
            
            '°°°° 5 UIT 8%
            .cells(29 + i, 1) = eRs!condicion1_txt    '31
            .cells(29 + i, 6) = eRs!ImpuestoUIT1
            
            '°°°° 20 UIT 14%
            .cells(30 + i, 1) = eRs!condicion2_txt    '32
            .cells(30 + i, 6) = eRs!ImpuestoUIT2
            
            '°°°° 35 UIT 17%
            .cells(31 + i, 1) = eRs!condicion3_txt    '33
            .cells(31 + i, 6) = eRs!ImpuestoUIT3
            
            '°°°° 45 UIT 20%
            .cells(32 + i, 1) = eRs!condicion4_txt    '34
            .cells(32 + i, 6) = eRs!ImpuestoUIT4
            
            '°°°° 45 UIT 30%
            .cells(33 + i, 1) = eRs!condicion5_txt    '35
            .cells(33 + i, 6) = eRs!ImpuestoUIT5
            
            'Parte 8 CREDITOS CONTRA EL IMPUESTO
             Valor = 35 + i                                   '37
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(35 + i, 1) = eRs!CreditoContraImp_txt        '37
            .cells(36 + i, 1) = eRs!CreditoContraImp2_txt       '38
            .cells(37 + i, 1) = eRs!CreditoContraImp3_txt       '39
            .cells(38 + i, 1) = eRs!CreditoContraImp4_txt       '40
            
            'Parte 9 IMPUESTO TOTAL RETENIDO
             Valor = 40 + i                                     '42
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(40 + i, 1) = eRs!Impuesto_txt
            .cells(40 + i, 6) = eRs!ImpTotalRetenido
            
            'Parte 10 FECHA
            .cells(43 + i, 1) = eRs!Fecha_txt                  '45
                ' FIRMAS
             Valor = 49 + i                                     '52
             Rango = "A" + Trim(Str(Valor)) + ":A" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(49 + i, 1) = eRs!Departamento_txt
             Valor = 49 + i
             Rango = "F" + Trim(Str(Valor)) + ":F" + Trim(Str(Valor))
             ObjExcel.Range(Rango).Font.fontStyle = "Negrita"
            .cells(49 + i, 6) = eRs!trabajador_txt
            
             i = i + 52   '58
             eRs.MoveNext
        Loop
                                
    End With
    ObjExcel.ActiveWindow.Zoom = 90
    ObjExcel.Range("A1:A1").Select

    ObjExcel.Visible = True

    MsgBox ("Reporte Generado Satisfactoriamente")

End Sub
