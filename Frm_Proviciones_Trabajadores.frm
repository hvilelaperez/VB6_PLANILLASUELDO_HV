VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Proviciones_Trabajadores 
   Caption         =   "Proviciones de Trabajadores"
   ClientHeight    =   6630
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14490
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   14490
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos De Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   1455
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   14295
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   10440
         Picture         =   "Frm_Proviciones_Trabajadores.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   360
         Width           =   975
      End
      Begin VB.Frame Frame2 
         Height          =   1080
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   9615
         Begin VB.Frame Fra_Fecha 
            Height          =   615
            Left            =   4680
            TabIndex        =   11
            Top             =   240
            Width           =   2415
            Begin MSComCtl2.DTPicker Dtp_Fecha 
               Height          =   285
               Left            =   840
               TabIndex        =   12
               Top             =   240
               Width           =   1485
               _ExtentX        =   2619
               _ExtentY        =   503
               _Version        =   393216
               CustomFormat    =   "MMM yyyy"
               Format          =   43515905
               CurrentDate     =   37887
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Fecha:"
               Height          =   195
               Left            =   240
               TabIndex        =   13
               Top             =   360
               Width           =   495
            End
         End
         Begin VB.TextBox Txt_Planilla 
            Height          =   285
            Left            =   1830
            TabIndex        =   7
            Top             =   600
            Width           =   2295
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   1080
            ScrollBars      =   1  'Horizontal
            TabIndex        =   1
            Top             =   600
            Width           =   735
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   1080
            MaxLength       =   3
            TabIndex        =   6
            Top             =   240
            Width           =   735
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   1830
            TabIndex        =   5
            Top             =   240
            Width           =   2295
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla"
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   645
            Width           =   855
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   120
            TabIndex        =   8
            Top             =   285
            Width           =   570
         End
         Begin VB.Line Line1 
            BorderWidth     =   2
            X1              =   4320
            X2              =   4320
            Y1              =   240
            Y2              =   840
         End
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   11520
         Picture         =   "Frm_Proviciones_Trabajadores.frx":0FDE
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   975
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4935
      Left            =   120
      TabIndex        =   0
      Top             =   1560
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   8705
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Proviciones_Trabajadores.frx":2A90
      Column(2)       =   "Frm_Proviciones_Trabajadores.frx":2B58
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Proviciones_Trabajadores.frx":2BFC
      FormatStyle(2)  =   "Frm_Proviciones_Trabajadores.frx":2D34
      FormatStyle(3)  =   "Frm_Proviciones_Trabajadores.frx":2DE4
      FormatStyle(4)  =   "Frm_Proviciones_Trabajadores.frx":2E98
      FormatStyle(5)  =   "Frm_Proviciones_Trabajadores.frx":2F70
      FormatStyle(6)  =   "Frm_Proviciones_Trabajadores.frx":3028
      ImageCount      =   0
      PrinterProperties=   "Frm_Proviciones_Trabajadores.frx":3108
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3840
      Top             =   6480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Proviciones_Trabajadores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Public objExcel As Excel.Application


Private Sub CmdBuscar_Click()

mostrar
GridEX1.SetFocus

End Sub

Sub mostrar()



On Error GoTo Fin


    
    strSQL = " EXEC RRHH_GENERAR_CALCULO_PROVICIONES  '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_Tipo.Text) & "','" & Format(Dtp_Fecha, "dd/mm/yyyy") & "'"





   
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    GridEX1.Columns("Cod_Fabrica").Visible = False
    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Trabajador").Width = 4800
    GridEX1.Columns("Fec_ingreso").Caption = "Fecha Ingreso"
    GridEX1.Columns("Fec_ingreso").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("Centro_Costo").Width = 5800
    GridEX1.Columns("Centro_Costo").Caption = "Centro Costo"
    GridEX1.Columns("Cts").Width = 1000
    
'Formato_Grilla
 

    
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub CmdImprimir_Click()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String

Dim Reg As ADODB.Recordset
On Error GoTo hand
Set Reg = New ADODB.Recordset
Reg.CursorLocation = adUseClient
'Reg.Open "exec co_muestra_telas_transferidas '" & vCo_CodOrdPro & "'", cConnect, adOpenStatic



  If GridEX1.RowCount = 0 Then Exit Sub

Call ExportExcel(GridEX1.ADORecordset)
'  Call Formato_Excel(GridEX1.ADORecordset)
'
'    Call Formato_Excel(ExportExcel)
   




Exit Sub
hand:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    Set oo = Nothing
End Sub

Public Function Formato_Excel(BASE_DATOS)
Dim Linea As Integer
Dim NUM_FIELDS As Integer
Dim i As Integer
Dim X As Integer
Dim Heading(100) As String
Dim Largo As String

NUM_FIELDS = BASE_DATOS.Fields.Count
For i = 1 To NUM_FIELDS
Heading(i) = BASE_DATOS.Fields(i - 1).Name
Next i

Set objExcel = New Excel.Application
objExcel.Visible = False 'lo hacemos visible

objExcel.SheetsInNewWorkbook = 1 'decimos cuantas hojas queremos en el nuevo documento
objExcel.Workbooks.Add 'añadimos el objeto al workbook
'NUMEROS
Linea = 5 '3
Colum = 0


'objExcel.Worksheets("HOJA1").Columns("A").ColumnWidth = 1000


With objExcel.ActiveSheet
'Formato de las celdas de los titulos
.Range("C2") = "REPORTE DE PROVICIONES ACUMULADAS"
.Range("C2").Font.Bold = True

.Range("C2").Font.Size = 15
.Range("C2").Font.Name = "ARIAL"

.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Borders.LineStyle = xlContinuous
.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Font.Bold = True
.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Font.Color = vbBlack
.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Font.Size = 10
.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Interior.Color = &HFFFF80
.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Font.Name = "ARIAL"



For X = 1 To NUM_FIELDS
.Cells(Linea - 1, X) = Heading(X)
Next X
End With

'esto nos sirve pa leer los datos desde
Do While Not BASE_DATOS.EOF
With BASE_DATOS
For X = 1 To NUM_FIELDS
objExcel.ActiveSheet.Cells(Linea, X).Value = .Fields(X - 1)
objExcel.ActiveSheet.Cells(Linea, X).Borders.LineStyle = xlContinuous

objExcel.ActiveSheet.Cells(Linea, X).Font.Size = 10
objExcel.ActiveSheet.Cells(Linea, X).Font.Name = "ARIAL"



Next X
Linea = Linea + 1
.MoveNext
End With
Loop

objExcel.Visible = True 'lo hacemos visible

Set objExcel = Nothing
End Function


Function ExportExcel(ByVal rs As ADODB.Recordset)
Dim oExcel As Excel.Application
Dim oWBook As Excel.Workbook
Dim oSheet As Excel.Worksheet
Dim iFila As Long, iCol As Integer, i As Integer

Set oExcel = New Excel.Application
Set oWBook = oExcel.Workbooks.Add
Set oSheet = oWBook.Worksheets(1)
Screen.MousePointer = vbHourglass
'iFila = 1
'iCol = 1

iFila = 5
iCol = 1

'Borders.LineStyle = xlContinuous
'
'.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Font.Bold = True
'.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Font.Color = vbBlack
'.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Font.Size = 10
'.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Interior.Color = &HFFFF80
'.Range(.Cells(Linea - 1, 1), .Cells(Linea - 1, NUM_FIELDS)).Font.Name = "ARIAL"

'objExcel.ActiveSheet.Range("C2") = "REPORTE DE PROVICIONES ACUMULADAS"

oSheet.Cells(1, 2).Range("b2") = "REPORTE DE PROVICIONES ACUMULADAS"
oSheet.Cells(1, 2).Range("b2").Font.Bold = True
oSheet.Cells(1, 2).Range("b2").Font.Color = vbBlack
oSheet.Cells(1, 2).Range("b2").Font.Size = 14
oSheet.Cells(1, 2).Range("b2").Font.Name = "ARIAL"
oSheet.Cells(1, 2).Range("b2").Merge 'Merge



rs.MoveFirst
For i = 0 To rs.Fields.Count - 1
    ' pone el nombre de los campos en la primera fila
    oSheet.Cells(iFila, i + 1) = rs.Fields(i).Name
    oSheet.Cells(iFila, i + 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(iFila, i + 1).Font.Bold = True
    oSheet.Cells(iFila, i + 1).Font.Color = vbBlack
    oSheet.Cells(iFila, i + 1).Font.Size = 10
    oSheet.Cells(iFila, i + 1).Interior.Color = &HFFFF80
    oSheet.Cells(iFila, i + 1).Font.Name = "ARIAL"
    
Next
iFila = iFila + 1

With oSheet
    ' carga los registros del recordset
    .Cells(iFila, iCol).CopyFromRecordset rs
'   .Cells(iFila, iCol).Borders.LineStyle = xlContinuous
'    objExcel.ActiveSheet.Cells(Linea, X).Borders.LineStyle = xlContinuous
     
    .Columns.AutoFit  ' ajusta el ancho de las columnas
'    iCol = iCol + 1
    
End With
oExcel.Visible = True
Set oExcel = Nothing
Screen.MousePointer = vbDefault
End Function


Private Sub Form_Load()
    Dtp_Fecha = Now
    BuscaFabrica 1
  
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
    
'    Txt_Tipo.SetFocus
    
    Unload frmBusqGeneral
   
    
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub BUSCA_TIPTRABAJADORING(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='" & Txtcod_Fabrica.Text & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% And cod_Fabrica ='" & Txtcod_Fabrica & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo.Text = Trim(Codigo)
                        Me.Txt_Planilla.Text = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
                    
                    
'                    If Txtcod_Fabrica = "001" Then
''                        txtAnhioSem.SetFocus
'
'                    Else
'                        dtpAnoMes.SetFocus
'                    End If

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADORING(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADORING(1)

            
        End If

        CmdBuscar.SetFocus

    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADORING(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADORING(1)

            
        End If
        CmdBuscar.SetFocus
'        Txt_tipo_ingreso.SetFocus
'        Limpiar_Reingresos

    End If
    
End Sub


