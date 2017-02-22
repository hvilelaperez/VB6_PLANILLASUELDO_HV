VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_ShowPlanilla_Consulta 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta De Planilla"
   ClientHeight    =   8790
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   12375
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "Frm_ShowPlanilla_Consulta.frx":0000
   ScaleHeight     =   8790
   ScaleWidth      =   12375
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FrmVale 
      Caption         =   "Imprimir Vale Prendas"
      Height          =   1305
      Left            =   315
      TabIndex        =   47
      Top             =   5280
      Visible         =   0   'False
      Width           =   4935
      Begin VB.CheckBox ChkExcel 
         Caption         =   "Exportar a Excel"
         Height          =   285
         Left            =   270
         TabIndex        =   51
         Top             =   870
         Width           =   1620
      End
      Begin VB.ComboBox CbVale_Establecimiento 
         Height          =   315
         Left            =   2235
         Style           =   2  'Dropdown List
         TabIndex        =   48
         Top             =   360
         Width           =   2415
      End
      Begin FunctionsButtons.FunctButt FunctVale 
         Height          =   375
         Left            =   2160
         TabIndex        =   49
         Top             =   780
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   661
         Custom          =   $"Frm_ShowPlanilla_Consulta.frx":0C42
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   350
         ControlSeparator=   110
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Establecimiento :"
         Height          =   195
         Left            =   240
         TabIndex        =   50
         Top             =   390
         Width           =   1200
      End
   End
   Begin VB.PictureBox frmVale_Prendas 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   270
      ScaleHeight     =   1185
      ScaleWidth      =   4905
      TabIndex        =   42
      Top             =   6645
      Visible         =   0   'False
      Width           =   4935
      Begin VB.PictureBox Pb1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         ScaleHeight     =   255
         ScaleWidth      =   4605
         TabIndex        =   43
         Top             =   600
         Width           =   4635
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "PROCESANDO VALE DE PRENDAS"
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
         Index           =   6
         Left            =   1080
         TabIndex        =   46
         Top             =   45
         Width           =   2520
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000006&
         X1              =   0
         X2              =   5640
         Y1              =   240
         Y2              =   240
      End
      Begin VB.Label LblProceso 
         AutoSize        =   -1  'True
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
         Index           =   0
         Left            =   120
         TabIndex        =   45
         Top             =   360
         Width           =   45
      End
      Begin VB.Label LblProceso 
         AutoSize        =   -1  'True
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
         Index           =   1
         Left            =   120
         TabIndex        =   44
         Top             =   960
         Width           =   45
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2115
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   12375
      Begin VB.CheckBox CheckImpCeros 
         Caption         =   "Imprimir Boletas en cero"
         Height          =   435
         Left            =   8400
         TabIndex        =   40
         Top             =   1320
         Width           =   2475
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Seleccionar  Todos "
         Height          =   375
         Left            =   8400
         TabIndex        =   39
         Top             =   1680
         Width           =   2295
      End
      Begin VB.OptionButton Opt_Lista_Codigo 
         Caption         =   "Lista Codigos"
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   1650
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.TextBox Txt_Fin 
         Height          =   285
         Left            =   4440
         MaxLength       =   4
         TabIndex        =   22
         Top             =   1320
         Width           =   780
      End
      Begin VB.TextBox Txt_Inicio 
         Height          =   285
         Left            =   3120
         MaxLength       =   4
         TabIndex        =   21
         Top             =   1320
         Width           =   780
      End
      Begin VB.OptionButton Opt_Rango 
         Caption         =   "Rango"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   4440
         TabIndex        =   16
         Top             =   960
         Width           =   3135
      End
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   3120
         MaxLength       =   10
         TabIndex        =   15
         Top             =   960
         Width           =   1335
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   3840
         TabIndex        =   12
         Text            =   "HIALPESA"
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3120
         MaxLength       =   3
         TabIndex        =   11
         Text            =   "002"
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   4440
         TabIndex        =   10
         Top             =   555
         Width           =   3105
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   3600
         MaxLength       =   4
         TabIndex        =   9
         Top             =   555
         Width           =   780
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   3120
         MaxLength       =   1
         TabIndex        =   8
         Text            =   "E"
         Top             =   555
         Width           =   420
      End
      Begin VB.OptionButton Opt_Todos 
         Caption         =   "Todos"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   10800
         TabIndex        =   6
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
         Caption         =   "Centro De costo"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   960
         Width           =   1455
      End
      Begin VB.OptionButton Opt_Trabajador 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   1335
      End
      Begin VB.Frame FraRelacion 
         Caption         =   "Relacion Codigos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Left            =   3120
         TabIndex        =   24
         Top             =   870
         Visible         =   0   'False
         Width           =   4485
         Begin VB.ListBox lstCods 
            Height          =   645
            ItemData        =   "Frm_ShowPlanilla_Consulta.frx":0CD9
            Left            =   2040
            List            =   "Frm_ShowPlanilla_Consulta.frx":0CDB
            TabIndex        =   26
            Top             =   180
            Width           =   2325
         End
         Begin VB.TextBox TxtCod 
            Height          =   285
            Left            =   540
            TabIndex        =   25
            Top             =   210
            Width           =   990
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "COD"
            Height          =   195
            Left            =   120
            TabIndex        =   29
            Top             =   255
            Width           =   345
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   ">>"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   1680
            TabIndex        =   28
            Top             =   255
            Width           =   225
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "(Doble Click en Cod para sacar de Lista)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   165
            Left            =   1560
            TabIndex        =   27
            Top             =   975
            Width           =   2760
         End
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Hasta"
         Height          =   195
         Left            =   3960
         TabIndex        =   20
         Top             =   1320
         Width           =   420
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Desde"
         Height          =   195
         Left            =   2280
         TabIndex        =   19
         Top             =   1320
         Width           =   465
      End
      Begin VB.Label Label2 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   1800
         TabIndex        =   17
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   2445
         TabIndex        =   14
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   2205
         TabIndex        =   13
         Top             =   540
         Width           =   810
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   0
      TabIndex        =   2
      Top             =   8145
      Width           =   12300
      _ExtentX        =   21696
      _ExtentY        =   953
      Custom          =   $"Frm_ShowPlanilla_Consulta.frx":0CDD
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1180
      ControlHeigth   =   520
      ControlSeparator=   50
   End
   Begin VB.Frame Frame2 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   1560
      Width           =   12375
      Begin VB.Frame Frame3 
         Caption         =   "Impresion Ordena por"
         Height          =   1365
         Left            =   3765
         TabIndex        =   34
         Top             =   1800
         Visible         =   0   'False
         Width           =   6165
         Begin VB.ComboBox CmbEstablecimiento 
            Height          =   315
            Left            =   240
            Style           =   2  'Dropdown List
            TabIndex        =   41
            Top             =   720
            Width           =   2055
         End
         Begin VB.OptionButton optestablecimiento 
            Caption         =   "Establecimiento"
            Height          =   345
            Left            =   240
            TabIndex        =   38
            Top             =   270
            Value           =   -1  'True
            Width           =   1485
         End
         Begin VB.OptionButton optcosto 
            Caption         =   "Centro de Costo"
            Height          =   345
            Left            =   2640
            TabIndex        =   37
            Top             =   270
            Width           =   1485
         End
         Begin VB.OptionButton opttrabajador 
            Caption         =   "Trabajador"
            Height          =   345
            Left            =   4620
            TabIndex        =   36
            Top             =   240
            Width           =   1185
         End
         Begin FunctionsButtons.FunctButt FunctButt4 
            Height          =   510
            Left            =   2640
            TabIndex        =   35
            Top             =   720
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_ShowPlanilla_Consulta.frx":1081
            Orientacion     =   0
            Style           =   1
            Language        =   1
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin VB.Frame fraSubsidio 
         Caption         =   "Subsidio"
         Height          =   1485
         Left            =   5550
         TabIndex        =   30
         Top             =   4890
         Visible         =   0   'False
         Width           =   3405
         Begin FunctionsButtons.FunctButt FunctButt3 
            Height          =   510
            Left            =   390
            TabIndex        =   33
            Top             =   720
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_ShowPlanilla_Consulta.frx":1118
            Orientacion     =   0
            Style           =   1
            Language        =   1
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.OptionButton optFormato2 
            Caption         =   "Formato 2"
            Height          =   345
            Left            =   1380
            TabIndex        =   32
            Top             =   270
            Value           =   -1  'True
            Width           =   1425
         End
         Begin VB.OptionButton optFormato1 
            Caption         =   "Formato 1"
            Height          =   345
            Left            =   240
            TabIndex        =   31
            Top             =   270
            Visible         =   0   'False
            Width           =   1125
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   5775
         Left            =   45
         TabIndex        =   1
         Top             =   600
         Width           =   12255
         _ExtentX        =   21616
         _ExtentY        =   10186
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_ShowPlanilla_Consulta.frx":11AF
         Column(2)       =   "Frm_ShowPlanilla_Consulta.frx":12BB
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowPlanilla_Consulta.frx":135F
         FormatStyle(2)  =   "Frm_ShowPlanilla_Consulta.frx":1497
         FormatStyle(3)  =   "Frm_ShowPlanilla_Consulta.frx":1547
         FormatStyle(4)  =   "Frm_ShowPlanilla_Consulta.frx":15FB
         FormatStyle(5)  =   "Frm_ShowPlanilla_Consulta.frx":16D3
         FormatStyle(6)  =   "Frm_ShowPlanilla_Consulta.frx":178B
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowPlanilla_Consulta.frx":186B
      End
   End
End
Attribute VB_Name = "Frm_ShowPlanilla_Consulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim strSQL As String, strSql2 As String, strSql3 As String, strSql4 As String
Dim mes As String
Public Snum_corre_planilla As String
Public Stip_planilla As String
Public scod_fabrica As String
Public Stip_trabajador As String
Public scod_trabajador As String
Public codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sopcion As String
Public sAno    As String
Public sMes    As String
Public fSubsidioS  As String
Public fSubsidioM  As String
Public NetoaPagarPatron As Double
Public sFlg_Gratificacion As String
Dim x As Integer
Dim sconcepto1 As String
Dim iRowAnterior As Long
Dim iColAnterior As Long
Dim bCargaGRid As Boolean
Dim bClickColSelec As Boolean
Dim Rs_Tickets As ADODB.Recordset
Dim Rs_PDF As ADODB.Recordset
Private sRuta_Boleta_Pdf As String

Dim strSQL_Vale As String
Dim oPrint As LibraryVB.clsPrintFile
Dim ContaFilas_Boleta As Integer, vcod_trabajador As String
Dim ContaFilas_Resumen As Integer
Dim Total_Ingresos As Double, Total_egresos As Double, Total_Aportes As Double
Dim Tipo_Impresion As Boolean, Aux As Integer

Dim Cadena As String
Dim i As Long
Dim vTrabajador As String
Dim Rs As New ADODB.Recordset
Dim Scosto As String

Dim sdesfabrica As String
Dim sruc As String
Dim sdetallefabrica As String

Dim Cods As String

Private Sub Check1_Click()

    If GridEX1.RowCount > 0 Then

        For i = 1 To GridEX1.RowCount
        
        If Check1.Value = 1 Then
            GridEX1.RowSelected(i) = True
            GridEX1.Value(GridEX1.Columns("sel").Index) = 1
            'GridEX1.RowSelected(GridEX1.Value(GridEX1.Columns("sel").Index)) = True
        Else
            GridEX1.RowSelected(i) = True
            GridEX1.Value(GridEX1.Columns("sel").Index) = 0
            End If
        
        Next i
    End If

End Sub

Private Sub BoletaPDF()

On Error GoTo errx
Dim Resultado As Variant
Dim i As Integer, Max As Double, Num_Sel As Integer, sError As Boolean
Dim strSQL As String
Dim msgTitulo As String
Dim VLman_arch As String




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


With GridEX1
    'Limpiando = True
    .Redraw = False: .MoveFirst
    
    Num_Sel = 0
    For i = 1 To .RowCount
        If (.Value(.Columns("Sel").Index) <> 0) Then
           Num_Sel = Num_Sel + 1
        End If
        .MoveNext
    Next
    
    If Num_Sel = 0 Then
       MsgBox "Seleccione el trabajador a Imprimir..", vbCritical + vbOKOnly, msgTitulo
       .Redraw = True
       Exit Sub
    End If
    
    Lbl1(6).Caption = "GENERANDO BOLETAS EN PDF"
    Max = (100 / (.RowCount + 1))
'    Pb1.Value = 0
    frmVale_Prendas.Visible = True
    FrmVale.Visible = False
    LblProceso(0).Caption = "COMPLETADO :": LblProceso(1).Caption = ""
    
    .MoveFirst: sError = False
    For i = 1 To .RowCount
        If (.Value(.Columns("Sel").Index) <> 0) Then
'           LblProceso(0).Caption = "COMPLETADO :  " + Format(Pb1.Value, "##") + " %"
           LblProceso(1).Caption = "TRABAJADOR : " & .Value(.Columns("CODIGO").Index) & "-" & .Value(.Columns("APELLIDO_PATERNO").Index) & " " & .Value(.Columns("APELLIDO_MATERNO").Index) & " " & .Value(.Columns("NOMBRE_TRABAJADOR").Index)
           LblProceso(1).Refresh
           
           Call ImprimirPdf
           
           
           frmVale_Prendas.Refresh
        End If
'        Pb1.Value = Pb1.Value + Max
        .MoveNext
    Next
    frmVale_Prendas.Visible = False
    .Redraw = True
    
    MsgBox "El Proceso Concluyo Satisfactoriamente", vbInformation, "Información"
    
    
End With
Exit Sub

errx:
    MsgBox err.Description, vbCritical, msgTitulo
    Screen.MousePointer = vbDefault


End Sub
Private Sub ImprimirPdf()
On Error GoTo err:
Dim oo As Object
Dim xCodBarras As String
Dim scod_fabrica As String, STipoTrab As String, SCodigoTrab As String


scod_fabrica = Trim(GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index))
STipoTrab = Mid(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 1, 1)
SCodigoTrab = Mid(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 2, 5)

sdesfabrica = Trim(DevuelveCampo("select des_fabrica from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
sruc = Trim(DevuelveCampo("select num_ruc from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
sdetallefabrica = Trim(DevuelveCampo("select descripcion_area from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))

strSQL = "RH_GENERA_MATRIZ_EMISION_BOLETA '2','" & scod_fabrica & "','" & STipoTrab & "','" & Snum_corre_planilla & "','','" & STipoTrab & "','" & SCodigoTrab & "','','2',''"
  
     
  Set Rs_PDF = CargarRecordSetDesconectado(strSQL, cCONNECT)

  If Rs_PDF.RecordCount > 0 Then

      Set oo = CreateObject("excel.application")
      oo.Visible = False
      oo.Workbooks.Open vRuta & "\RptBoletaPagoPDF.xlt"
      oo.DisplayAlerts = False
      oo.Run "Reporte", Rs_PDF, sdesfabrica, sruc, sdetallefabrica, cCONNECT, vemp, sRuta_Boleta_Pdf

      Set oo = Nothing

  Else
      Call MsgBox("No hay datos para mostrar", vbInformation, "Mensaje")
  End If
   
  
Exit Sub
err:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub




Private Sub Form_Load()
    vNumFilas_Boleta = 30
    ContaFilas_Boleta = 20
    ContaFilas_Resumen = 0
    vcod_trabajador = ""
    Total_Ingresos = 0
    Total_egresos = 0
    Total_Aportes = 0
    
    frmVale_Prendas.Top = 3200: frmVale_Prendas.Left = 3280
    frmVale_Prendas.Width = 4935: frmVale_Prendas.Height = 1300
    
    FrmVale.Top = frmVale_Prendas.Top: FrmVale.Left = frmVale_Prendas.Left
    FrmVale.Width = frmVale_Prendas.Width: FrmVale.Height = frmVale_Prendas.Height
    
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    FunctButt1.FunctionsUser = sSeguridad
    
    strSQL = "SELECT ESTABLICIMIENTO = UPPER(LTRIM(RTRIM(DES_ESTABLECIMIENTO))) + SPACE(100) + COD_ESTABLECIMIENTO  FROM RH_ESTABLECIMIENTOS"
    LlenaCombo CmbEstablecimiento, strSQL, cCONNECT
    
    LlenaCombo CbVale_Establecimiento, strSQL, cCONNECT
    
End Sub

Private Sub imprimir_boleta()
       
    scod_fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
    Stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1)
    scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
    
    If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "04" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "03" And GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) = "001" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "09" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "15" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "21" Then
        'Imprimir_CRYSTAL
        If (TxtTip_Trabajador = "O" Or TxtTip_Trabajador = "o") And scod_fabrica = "001" Then
            Call data_boleta
        End If
        
        If (TxtTip_Trabajador = "E" Or TxtTip_Trabajador = "e") And scod_fabrica = "001" Then
            Call data_boleta_Empleado
        End If
        
        If UCase(TxtTip_Trabajador) = "P" And scod_fabrica = "001" Then
            Call data_boleta_Empleado
        End If
    End If
        
    If scod_fabrica = "002" And TxtTip_Trabajador = "O" And (GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "03") Then
        Call data_boleta_hialpesa_Obreros
    End If
    
    If scod_fabrica = "002" And TxtTip_Trabajador = "E" And (GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "03") Then
        Call data_boleta_hialpesa_Empleados
    End If
    
   'IMPRIMIR_DOCSALIDA

    If fSubsidioS = "S" Or fSubsidioM = "S" Then
      'If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "05" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "06" Then
      Call data_boleta_CottonHialpesa
      'End If
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frame3.Visible = True
        
    '    scod_fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
    '    stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1)
    '    sCod_trabajador = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
    '
    '    If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "04" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "03" And GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) = "001" Then
    '        'Imprimir_CRYSTAL
    '        If TxtTip_Trabajador = "O" And scod_fabrica = "001" Then
    '        Call data_boleta
    '        End If
    '        If TxtTip_Trabajador = "E" And scod_fabrica = "001" Then
    '        Call data_boleta_Empleado
    '        End If
    '    End If
    '
    '    If scod_fabrica = "002" And TxtTip_Trabajador = "O" And (GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "03") Then
    '        Call data_boleta_hialpesa_Obreros
    '    End If
    '
    '    If scod_fabrica = "002" And TxtTip_Trabajador = "E" And (GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "03") Then
    '        Call data_boleta_hialpesa_Empleados
    '    End If
    '        'IMPRIMIR_DOCSALIDA
    '
    '      If fSubsidioS = "S" Or fSubsidioM = "S" Then
    '        'If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "05" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "06" Then
    '        Call data_boleta_CottonHialpesa
    '        'End If
    '      End If
    '
        
        Case "RESUMEN"
            If GridEX1.RowCount = 0 Then Exit Sub
            Reporte
        
        Case "CONSULTAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_Consulta_Conceptos.Txt_Codigo = GridEX1.Value(GridEX1.Columns("CODIGO").Index)
            Frm_Consulta_Conceptos.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("APELLIDO_PATERNO").Index) + " " + GridEX1.Value(GridEX1.Columns("APELLIDO_MATERNO").Index) + " " + GridEX1.Value(GridEX1.Columns("NOMBRE_TRABAJADOR").Index)
            Frm_Consulta_Conceptos.DTPicker1 = GridEX1.Value(GridEX1.Columns("Fec_Ingreso").Index)
            Frm_Consulta_Conceptos.Txt_Codigocosto = GridEX1.Value(GridEX1.Columns("Cod_CenCost").Index)
            Frm_Consulta_Conceptos.scod_fabrica = Txtcod_Fabrica
            
            Frm_Consulta_Conceptos.Txt_CentroCosto = GridEX1.Value(GridEX1.Columns("Descripcion").Index)
            Frm_Consulta_Conceptos.Txt_Cod_Clase_Planilla = GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index)
            Frm_Consulta_Conceptos.Txt_Clase_Planilla = GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index)
            
            Frm_Consulta_Conceptos.Stip_planilla = Stip_planilla
            Frm_Consulta_Conceptos.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
            Frm_Consulta_Conceptos.Stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1)
            Frm_Consulta_Conceptos.Snum_corre_planilla = Snum_corre_planilla
            Frm_Consulta_Conceptos.mostrar
            Frm_Consulta_Conceptos.Show 1
        
        Case "OFICIAL"
                If GridEX1.RowCount = 0 Then Exit Sub
                'If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Then
                    If Txtcod_Fabrica = "001" And Stip_planilla = "O" Then
                        Call Planilla_Resumen_Obreros
                    Else
                        Resumen_Oficial
                    End If
                    
                'Else
                '    MsgBox "SOLO PARA HIALPESA", vbCritical, "SISTEMA DE PLANILLAS"
                'End If
                
        Case "HORIZONTAL"
                
                ReporteHorizontal
            
        Case "IMPRDETASUBSI"
            fraSubsidio.Visible = True
            FunctButt3.SetFocus
                'ReporteSUBSI
                
        Case "IMPRIMIR_VALE"
        
            Dim Rs As ADODB.Recordset
            Set Rs = New Recordset
            strSQL = "SELECT TOP 1 * FROM RH_PLANILLA_MENSUAL_DETALLE " & _
                     "WHERE Cod_Fabrica='" & Txtcod_Fabrica.Text & "' and Num_Corre_Planilla=" & Snum_corre_planilla & " and Tip_Planilla='" & Stip_planilla & "' and Tip_Planilla+Tip_Concepto+Cod_Concepto in('E407','O456')"
            Rs.Open strSQL, cCONNECT, 3, 1
            
            If Not Rs.EOF Then
                FrmVale.Visible = True
            End If
        Case "MIGRAR_VALE"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call Migrar_Vale_SCAV
            
        Case "BOLETAPDF"
            If MsgBox("¿Desea Convertir en PDF las Boletas de los Trabajadores?", vbQuestion + vbYesNo, "Pregunta") = vbYes Then
                Call BoletaPDF
            End If
                
        Case "IMPRIMIR_EPS"
            If GridEX1.RowCount = 0 Then Exit Sub
            Imprimir_EPS
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub Migrar_Vale_SCAV()
   Dim sTit As String
   Dim sCant_Reg As Integer
   On Error GoTo lblError
    
   sTit = "Transmitir Vale de Gestión a SCAV"
    
   If MsgBox("Esta Usted Seguro de Migrar los Vales al Sistema de SCAV...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub

   strSQL = ""
   strSQL = "EXEC RH_Carga_Vale_Grati_Util_DBSACV '" & Txtcod_Fabrica & "','" & Stip_planilla & "'," & Snum_corre_planilla & ",'" & vusu & "','" & ComputerName & "'"
   Call ExecuteSQL(cCONNECT, strSQL)
    
    
   sCant_Reg = Trim(DevuelveCampo("SELECT COUNT(*) FROM DBSACV.dbo.tmp_saldos_trabajador where c_nomb_host = '" & ComputerName & "' and c_usua_regi = '" & vusu & "'", cCONNECT))
    
   If sCant_Reg > 0 Then
      strSQL = ""
      strSQL = "EXEC DBSACV.dbo.sp_confirma_saldos_trabajadores '" & ComputerName & "','" & vusu & "'"
      Call ExecuteSQL(cCONNECT, strSQL)
   End If
    
   MsgBox "Proceso Generado satisfactoriamente...", vbInformation, Me.Caption
   
Exit Sub
lblError:
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
    Exit Sub
    
End Sub

'llena grilla  de consulta
Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
    If Me.Opt_Lista_Codigo Then
        Call lst_cods
    End If

    strSQL = "RH_MUESTRA_TRABAJADORES_PLANILLA '" & sopcion & "','" & Stip_planilla & "','" & Snum_corre_planilla & "','" & Txtcod_Fabrica & "','" & TxtTip_Trabajador & _
    "','" & TxtCod_Trabajador & "','" & Txt_Centro & "','" & Txt_Inicio & "','" & Txt_Fin & "','" & Cods & "'"
    
    strSQL_Vale = "'" & sopcion & "','" & Stip_planilla & "','" & Snum_corre_planilla & "','" & Txtcod_Fabrica & "','" & TxtTip_Trabajador & _
    "','" & TxtCod_Trabajador & "','" & Txt_Centro & "','" & Txt_Inicio & "','" & Txt_Fin & "','" & Cods & "'"
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    GridEX1.Columns("Cod_Fabrica").Width = 0
    GridEX1.Columns("Cod_Clase_Planilla").Width = 0
    GridEX1.Columns("Descripcion_Clase_Planilla").Width = 0
    GridEX1.Columns("Cuenta").Width = 0

    GridEX1.Columns("CODIGO").Width = 800
    GridEX1.Columns("CODIGO").Caption = "Codigo"
    GridEX1.Columns("CODIGO").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("NOMBRE_TRABAJADOR").Width = 1500
    GridEX1.Columns("NOMBRE_TRABAJADOR").Caption = "Nombre"
    GridEX1.Columns("NOMBRE_TRABAJADOR").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("APELLIDO_PATERNO").Width = 1500
    GridEX1.Columns("APELLIDO_PATERNO").Caption = "Apell Paterno"
    GridEX1.Columns("APELLIDO_PATERNO").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("APELLIDO_MATERNO").Width = 1500
    GridEX1.Columns("APELLIDO_MATERNO").Caption = "Apell Materno"
    GridEX1.Columns("APELLIDO_MATERNO").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cod_CenCost").Width = 1000
    GridEX1.Columns("Cod_CenCost").Caption = "Codigo"
    GridEX1.Columns("Cod_CenCost").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Fec_Ingreso").Width = 1200
    GridEX1.Columns("Fec_Ingreso").Caption = "FecIngreso"
    GridEX1.Columns("Fec_Ingreso").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Descripcion").Width = 2000
    GridEX1.Columns("Descripcion").Caption = "Centro Costo"
    GridEX1.Columns("Descripcion").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Ano").Width = 800
    GridEX1.Columns("Ano").Caption = "Ano"
    GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
    
    If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "04" Then
        GridEX1.Columns("Mes").Width = 700
        GridEX1.Columns("Mes").Caption = "Semana"
        GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter
    Else
        GridEX1.Columns("Mes").Width = 700
        GridEX1.Columns("Mes").Caption = "Mes"
        GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter
    End If
    
    'If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "02" Then
    GridEX1.Columns("Importe").Width = 800
    GridEX1.Columns("Importe").Caption = "Importe"
    GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("Importe").Format = "###,##0.00"
    'End If
    
    GridEX1.Columns("SEL").ColumnType = jgexCheckBox
    GridEX1.Columns("SEL").Visible = True
    GridEX1.Columns("SEL").EditType = jgexEditCheckBox
    GridEX1.Columns("SEL").Width = 500
Exit Sub

Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

End Sub

Private Sub FunctVale_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            If Len(CbVale_Establecimiento) > 0 Then
                If ChkExcel.Value = 1 Then
                    Call Imprimir_Vale_Excel
                Else
                    Call Imprimir_Vale
                End If
                FrmVale.Visible = False
            End If
        Case "CANCELAR"
            FrmVale.Visible = False
    End Select
End Sub


Private Sub GridEX1_Click()
'On Error Resume Next
    Dim ColIndex As Long
    Dim oRowData As JSRowData
    Dim SGRUPO As String
    Dim irow As Long
    Dim i As Long
    Dim sCaptionGroup As String
    
    bCargaGRid = True

    If GridEX1.RowCount > 0 Then
        ColIndex = GridEX1.Columns("Sel").Index ' GridEX1.Col
'        If Not GridEX1.IsGroupItem(GridEX1.Row) Then
'            If UCase(GridEX1.Columns(ColIndex).Key) = "SEL" Then
'                bClickColSelec = True
'                SendKeys "{ENTER}"
'            End If
'        Else
'            If GridEX1.IsGroupItem(GridEX1.Row) Then
'            End If
'        End If
'GridEX1.Value(GridEX1.Columns("sel").Index) = True
    End If
End Sub

Function IMPRIMIR_DOCSALIDA() As Boolean
Dim strSQL As String
Dim sNomPartida As String
ilin = 0
Set oPrint = New clsPrintFile
    IMPRIMIR_DOCSALIDA = False
    Close #1
'    Open "C:\Boleta.txt" For Output As #1
    ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
    Open "D:\Boleta.txt" For Output As #1
    
    Plin Chr(15) & "   "
    Plin "     "
    Plin "     "
    Plin "     "
    Plin "     "
    Plin "     "
    
    sNomPartida = IMPRIME_CAB_DOCSALIDA
    IMPRIME_DET_DOCSALIDA sNomPartida
    
    Close #1
'    oPrint.SendPrint "c:\Boleta.txt"
    ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
    oPrint.SendPrint "D:\Boleta.txt"
    Set oPrint = Nothing
    IMPRIMIR_DOCSALIDA = True
End Function

Function IMPRIME_CAB_DOCSALIDA() As String
Dim RsPro As ADODB.Recordset, Rs As ADODB.Recordset
Dim strCadena As String
Dim varDescripcion As String
Dim sOrden As String
Dim iespacios As Long

    Set RsPro = New ADODB.Recordset
    RsPro.ActiveConnection = cCONNECT
    RsPro.CursorLocation = adUseClient
    RsPro.CursorType = adOpenStatic
    strSQL = "RH_MUESTRA_CABECERA_BOLETA '" & scod_fabrica & "','" & Stip_trabajador & "','" & scod_trabajador & "','" & Snum_corre_planilla & "','" & Stip_planilla & "'"
    
    RsPro.Open strSQL
       
    If Not RsPro.EOF Then
        strCadena = Space(50) & "DEL" & Space(5) & RsPro!Fecha_Inicio_Planilla & " AL " & Space(5) & RsPro!Fecha_Fin_Planilla
        Plin strCadena
        Plin "     "
        strCadena = Space(5) & Trim(RsPro.Fields("Linea1").Value) & Space(20)
        strCadena = strCadena & Trim(RsPro.Fields("FEC_INGRESO").Value) & Space(10)
        strCadena = strCadena & Trim(RsPro.Fields("FEC_CESE").Value) & Space(10) & AlExp(RsPro!BASICO, 10)
        Plin strCadena
        
        Plin "     "
        
        strCadena = Space(5) & AlExp(RsPro!CENTRO_COSTO, 25) & Space(30) & AlExp(RsPro!Descripcion, 25)
        Plin strCadena
        
        Plin "     "
        
        strCadena = Space(25) & AlExp(RsPro!Cargo, 25) & Space(10) & AlExp(RsPro!DNI, 10) & Space(10)
        Plin strCadena
        
        Plin "     "
        
        strCadena = Space(25) & AlExp(RsPro!Planta, 25) & Space(10) & AlExp(RsPro!DIAS_TRABAJADAS, 3) & Space(10) & AlExp(RsPro!HORAS_TRABAJADAS, 3)
        Plin strCadena
        
        Plin "     "
        
        strCadena = Space(60) & AlExp(RsPro!EXTRAS25, 5) & Space(5) & AlExp(RsPro!EXTRAS35, 5) & Space(5) & AlExp(RsPro!EXTRAS50, 5) & Space(5) & AlExp(RsPro!DOBLES, 5)
        Plin strCadena
    
    Else
        strCadena = ""
        Plin strCadena
    End If

    Plin "     "
    Plin "     "

End Function


Sub IMPRIME_DET_DOCSALIDA(sNomPartida As String)
Dim Rs As ADODB.Recordset
Dim Rsdes As ADODB.Recordset
Dim RsPatr As ADODB.Recordset
Dim varNroReg As Integer
Dim NroReg As Integer
Dim NumTotReg As Integer
Dim strCadena As String
Dim StrTotal As String
Dim varObserv As Integer
Dim varObserv1 As String
Dim i As Integer
Dim iMaxLen As Integer
Dim varDescripcion As String
Dim vFila As Integer
Dim vExcede As Integer
Dim sDescripcion As String, sUnd As String
Dim SUNID As String
Dim SCANTI As String
Dim Linea2 As String
Dim Linea3 As String
Dim xLinea2 As Integer
Dim xLinea3 As Integer
Dim TotIngresos As Double
Dim TotDescuentos As Double
Dim TotPatrones As Double
Dim nreg As Long

Set Rs = New ADODB.Recordset
Rs.ActiveConnection = cCONNECT
Rs.CursorLocation = adUseClient
Rs.CursorType = adOpenStatic

Rs.Open "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS '" & Stip_planilla & "','" & Snum_corre_planilla & "','002','" & Stip_trabajador & "','" & scod_trabajador & "','1'"

Set Rsdes = New ADODB.Recordset
Rsdes.ActiveConnection = cCONNECT
Rsdes.CursorLocation = adUseClient
Rsdes.CursorType = adOpenStatic

Rsdes.Open "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS '" & Stip_planilla & "','" & Snum_corre_planilla & "','002','" & Stip_trabajador & "','" & scod_trabajador & "','2'"

Set RsPatr = New ADODB.Recordset
RsPatr.ActiveConnection = cCONNECT
RsPatr.CursorLocation = adUseClient
RsPatr.CursorType = adOpenStatic

RsPatr.Open "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS '" & Stip_planilla & "','" & Snum_corre_planilla & "','002','" & Stip_trabajador & "','" & scod_trabajador & "','5'"

iMaxLen = 86

If Rs.RecordCount Then
    varNroReg = 1
    NroReg = 1
    xLinea2 = 1
    xLinea3 = 1
    Rs.MoveFirst
    vExcede = 0
    
    'xLinea2 = Rsdes.RecordCount
    'xLinea3 = RsPatr.RecordCount
    Rs.MoveFirst
    If Rsdes.RecordCount <> 0 Then Rsdes.MoveFirst
    If RsPatr.RecordCount <> 0 Then RsPatr.MoveFirst
    
    For i = 1 To Rs.RecordCount
        strCadena = Space(10) & AlExp(Rs!Descripcion, 20) & Space(5) & AlExp(Rs!importe, 8)
        Linea2 = Space(6) & AlExp(Rsdes!Descripcion, 20) & Space(5) & AlExp(Rsdes!importe, 8)
        Linea3 = Space(6) & AlExp(RsPatr!Descripcion, 20) & Space(5) & AlExp(RsPatr!importe, 8)
       
        TotIngresos = TotIngresos + Rs!importe
        
        If Rsdes.RecordCount <> 0 Then
            If xLinea2 = Rsdes.RecordCount Then
                  strCadena = strCadena
            Else
                strCadena = strCadena + Linea2
                TotDescuentos = TotDescuentos + Rsdes!importe
                Rsdes.MoveNext
                xLinea2 = xLinea2 + 1
            End If
        End If
        
        If RsPatr.RecordCount <> 0 Then
            If xLinea3 = RsPatr.RecordCount Then
                strCadena = strCadena
            Else
                strCadena = strCadena + Linea3
                TotPatrones = TotPatrones + RsPatr!importe
                RsPatr.MoveNext
                xLinea3 = xLinea3 + 1
            End If
        End If

        Plin strCadena
        nreg = nreg + 1
        Rs.MoveNext
    Next
    
    Plin " "
    Plin " "
    Plin " "
    Plin " "
    Plin " "
    Plin " "
    
    StrTotal = Space(35) + AlExp(TotIngresos, 8) + Space(31) + AlExp(TotDescuentos, 8) + Space(31) + AlExp(TotPatrones, 8)
    Plin StrTotal
    Plin Chr(12)

    'For I = NroReg To 14
    '    Plin "     "
    'Next
    
'        IMPRIME_REF_DOCSALIDA sNomPartida
    If vExcede = 1 Then MsgBox "La Cantidad De la Boleta, verifique", vbInformation, Me.Caption
    End If

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            FrmVale.Visible = False
            mostrar
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            If optFormato1.Value Then
                ReporteSUBSI
            Else
                ReporteSUBSI2
            End If
        Case "CANCELAR"
            fraSubsidio.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            imprimir_boleta
            Frame3.Visible = False
        Case "CANCELAR"
            Frame3.Visible = False
    End Select
End Sub
'metodo para habilitar solo la columna sel
Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Select Case ColIndex
        Case Is = GridEX1.Columns("SEL").Index
            Cancel = False
        Case Else
            Cancel = True
    End Select
End Sub

Private Sub Opt_Costo_Click()
    TxtCod_Trabajador = ""
    TxtNom_Trabajador = ""
    sopcion = "3"
    FraRelacion.Visible = False
End Sub

Private Sub Opt_Lista_Codigo_Click()
    sopcion = "5"
    FraRelacion.Visible = True
End Sub

Private Sub Opt_Rango_Click()
    TxtCod_Trabajador = ""
    TxtNom_Trabajador = ""
    Txt_Inicio = ""
    Txt_Fin = ""
    Txt_Centro = ""
    Txt_Descosto = ""
    sopcion = "4"
    Txt_Inicio.SetFocus
    FraRelacion.Visible = False
End Sub

Private Sub Opt_Todos_Click()
    sopcion = "1"
    FraRelacion.Visible = False
End Sub

Private Sub Opt_Trabajador_Click()
    Txt_Centro = ""
    Txt_Descosto = ""
    sopcion = "2"
    TxtCod_Trabajador.SetFocus
    FraRelacion.Visible = False
    End Sub

Private Sub optcosto_Click()
    CmbEstablecimiento.Visible = False
End Sub

Private Sub optestablecimiento_Click()
    CmbEstablecimiento.Visible = True
End Sub

Private Sub OptTrabajador_Click()
    CmbEstablecimiento.Visible = False
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaCosto 1
        FunctButt2.SetFocus
        If Txt_Centro = "" Then BuscaCosto 2
    End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaCosto 2
        FunctButt2.SetFocus
    End If
End Sub

Private Sub Txt_Fin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Txt_Fin = Format(Txt_Fin, "0000")
        FunctButt2.SetFocus
    End If
End Sub

Private Sub Txt_Inicio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Txt_Inicio = Format(Txt_Inicio, "0000")
        Txt_Fin.SetFocus
    End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(2)
        FunctButt2.SetFocus
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        FunctButt2.SetFocus
    End If
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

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
        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
        TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
    End If

    If Trim(codigo) <> "" Then
        TxtTip_Trabajador.Text = codigo
        TxtCod_Trabajador.Text = Descripcion
        TxtNom_Trabajador.Text = TipoAdd
        codigo = "": Descripcion = "": TipoAdd = ""
    End If

    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaCosto(Opcion As String)
Dim rstAux As ADODB.Recordset
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Txtcod_Fabrica & "'"
    
    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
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
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Centro De costo (" & Opcion & ")"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
    
    If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "02" Then
            oo.Workbooks.Open App.Path & "\RH_PLANILLA_RESUMEN.XLT"
    End If
    
    If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) <> "02" Then
        oo.Workbooks.Open App.Path & "\RH_PLANILLA_RESUMEN_MES.XLT"
    End If
       
    oo.Visible = True
    oo.DisplayAlerts = False
    
    If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "02" Then
        oo.Run "REPORTE", GridEX1.ADORecordset, GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index), GridEX1.Value(GridEX1.Columns("Ano").Index), GridEX1.Value(GridEX1.Columns("Mes").Index), cCONNECT
    Else
        oo.Run "REPORTE", GridEX1.ADORecordset, GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index), GridEX1.Value(GridEX1.Columns("Ano").Index), GridEX1.Value(GridEX1.Columns("Mes").Index), GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index), cCONNECT
    End If
 
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub ReporteHorizontal()
Dim oo As Object

On Error GoTo AceptarErr

    Screen.MousePointer = 11

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_ImprimePlanillaHorizontal.xlt"
    oo.Visible = True

    oo.Run "Reporte", cCONNECT, "RH_Muestra_Detalle_Planilla_Horizontal '" & Txtcod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & Snum_corre_planilla & "'", GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index), GridEX1.Value(GridEX1.Columns("Ano").Index), GridEX1.Value(GridEX1.Columns("Mes").Index), GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index)
    Screen.MousePointer = 0

    oo.Visible = True
    Set oo = Nothing

    Exit Sub

AceptarErr:
    MsgBox err.Description, vbCritical
    Screen.MousePointer = 0
End Sub
Private Sub Imprimir_Vale()
Dim xls As Object, xlsHoja As Object
Dim Linea As Integer, Texto As String, Fecha_Texto As String, Var As String, Max As Double, Cuerpo As Integer, strSQL_Vale2 As String
Dim xCarpeta  As String, xArchivo As String
On Error GoTo AceptarErr


    strSQL_Vale2 = strSQL_Vale + ",'" & Right(CbVale_Establecimiento.Text, 2) & "'"

    Set Rs = New Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "RH_MUESTRA_TRABAJADORES_PLANILLA_VALE_PRENDAS " + strSQL_Vale2, cCONNECT, 3, 1
        
    Screen.MousePointer = vbHourglass
    

    If Rs.RecordCount = 0 Then
        FrmVale.Visible = False
        frmVale_Prendas.Visible = False
        Screen.MousePointer = vbDefault
        MsgBox "No hay registros a Genererar..", vbExclamation, "Vale Prendas PDF"
        Exit Sub
    End If
    
    Max = (100 / (Rs.RecordCount)) - 0.001
'    Pb1.Value = 0
    frmVale_Prendas.Visible = True
    FrmVale.Visible = False
    LblProceso(0).Caption = "COMPLETADO :": LblProceso(1).Caption = ""
    
    Do While Not Rs.EOF
        
        Linea = 1: Cuerpo = 1
    
'        LblProceso(0).Caption = "COMPLETADO :  " + Format(Pb1.Value, "##") + " %"
        LblProceso(1).Caption = "TRABAJADOR : " & Rs(2) & " " & Rs(3) & " " & Rs(4)
        
        Set xls = CreateObject("Excel.Application")
        xls.Workbooks.Add (-4167) 'Si creo un nuevo libro. xlWBATWorksheet = -4167
        
        Set xlsHoja = xls.Worksheets.Add
        xlsHoja.Name = "Datos"
        xls.Worksheets(xlsHoja.Name).Activate
        xls.Worksheets(xlsHoja.Name).Columns("A:AZ").Font.Name = "Arial"
        xls.Worksheets(xlsHoja.Name).Columns("A:AZ").ColumnWidth = 5.5
        xls.Worksheets(xlsHoja.Name).Columns("A:AZ").Font.Size = 12
               
        Fecha_Texto = Format(Rs.Fields("Valido"), "dd") & " de " & UCase(Left(Format(Rs.Fields("Valido"), "mmmm"), 1)) & Mid(Format(Rs.Fields("Valido"), "mmmm"), 2, 100) & " del " & Format(Rs.Fields("Valido"), "yyyy")
        Texto = "Vale de prendas de vestir a favor de " & Rs(2) & " " & Rs(3) & " " & Rs(4)
        Texto = Texto & ", ascendente a la Suma de " & Rs(7) & " (S/. " & Format(Rs(6), "#,##0.00") & "), "
        Texto = Texto & "valido a partir del " & Fecha_Texto & ", en el local ubicado en " & Rs(12)
    
        Var = "A" & CStr(Int((Linea + 4))) & ":" & "N" & CStr(Linea + 4)
        xls.Worksheets(xlsHoja.Name).Range(Var).MergeCells = True
        xls.Worksheets(xlsHoja.Name).Range(Var).Font.FontStyle = "Negrita"
        xls.Worksheets(xlsHoja.Name).Range(Var).HorizontalAlignment = xlCenter
                    
        Var = "A" & CStr(Int((Linea + 7))) & ":" & "N" & CStr(Linea + 13)
        xls.Worksheets(xlsHoja.Name).Range(Var).MergeCells = True
        xls.Worksheets(xlsHoja.Name).Range(Var).VerticalAlignment = xlTop
              
        xls.ActiveSheet.Cells(Linea, 1) = Rs(11): Linea = Linea + 1
        xls.ActiveSheet.Cells(Linea, 1) = "RUC: " + Rs(10): Linea = Linea + 3
        xls.ActiveSheet.Cells(Linea, 1) = "VALE DE PRENDAS DE VESTIR": xls.ActiveSheet.Cells(Linea, 1).Font.Size = 13: Linea = Linea + 3
        
        xls.ActiveSheet.Cells(Linea, 1) = Texto
        xls.ActiveSheet.Cells(Linea, 1).Font.Size = 14
        xls.ActiveSheet.Cells(Linea, 1).WrapText = True
        xls.ActiveSheet.Cells(Linea, 1).HorizontalAlignment = xlJustify

        Linea = Linea + 8
        
        xls.ActiveSheet.Cells(Linea, 14) = "Lima, " & Fecha_Texto: xls.ActiveSheet.Cells(Linea, 14).HorizontalAlignment = xlRight
        Linea = Linea + 5
                    
        Var = "B" & CStr(Int((Linea - 1))) & ":" & "F" & CStr(Linea - 1)
        xls.Worksheets(xlsHoja.Name).Range(Var).Borders(4).Weight = 1
        Var = "I" & CStr(Int((Linea - 1))) & ":" & "M" & CStr(Linea - 1)
        xls.Worksheets(xlsHoja.Name).Range(Var).Borders(4).Weight = 1
        
        Var = "B" & CStr(Int((Linea))) & ":" & "F" & CStr(Linea)
        xls.Worksheets(xlsHoja.Name).Range(Var).MergeCells = True
        Var = "I" & CStr(Int((Linea))) & ":" & "M" & CStr(Linea)
        xls.Worksheets(xlsHoja.Name).Range(Var).MergeCells = True
        
        
        xls.ActiveSheet.Cells(Linea, 2) = "FIRMA DEL EMPLEADOR"
        xls.ActiveSheet.Cells(Linea, 2).HorizontalAlignment = xlCenter
        xls.ActiveSheet.Cells(Linea, 2).Font.FontStyle = "Negrita"
        xls.ActiveSheet.Cells(Linea, 2).Font.Size = 12
        
        xls.ActiveSheet.Cells(Linea, 9) = "FIRMA DEL TRABAJADOR"
        xls.ActiveSheet.Cells(Linea, 9).HorizontalAlignment = xlCenter
        xls.ActiveSheet.Cells(Linea, 9).Font.FontStyle = "Negrita"
        xls.ActiveSheet.Cells(Linea, 9).Font.Size = 12
        
        xls.Worksheets(xlsHoja.Name).Rows(Linea).RowHeight = 17.4
        
        Linea = Linea + 3
        xls.ActiveSheet.Cells(Linea, 1) = "NOTA: CONSUMIR EL VALE ANTES DE CUMPLIR 1 AÑO"
        xls.ActiveSheet.Cells(Linea, 1).HorizontalAlignment = xlLeft
        xls.ActiveSheet.Cells(Linea, 1).Font.FontStyle = "Negrita"
        xls.ActiveSheet.Cells(Linea, 1).Font.Size = 12
        xls.Worksheets(xlsHoja.Name).Rows(Linea).RowHeight = 15.75
        
        If Cuerpo = 1 Then
           Linea = Linea + 5: Cuerpo = 2
        Else
           Cuerpo = 1: Linea = Linea + 2
        End If
        
        xCarpeta = "C:\BOLETAS_PDF\"
        
        
        xArchivo = "VAL_" & Rs.Fields("Nro_DocIde") & "_" & Rs.Fields("ARCHIVO") 'Range("C7")
        'MkDir (xArchivo)
        xls.ActiveSheet.Pictures.Insert((Trim(DevuelveCampo("SELECT Ruta_Firma FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA = '" & vemp & "'", cCONNECT)))).Select
        xls.Selection.ShapeRange.Top = xls.ActiveSheet.Range("C14").Top
        xls.Selection.ShapeRange.Left = xls.ActiveSheet.Range("B14").Left
       

        'ActiveSheet.Pictures.Insert("C:\grafico.png").Select
        'Orientación de Hoja
        xls.ActiveSheet.PageSetup.Orientation = 1
    
        'Configuración de márgenes:
        xls.ActiveSheet.PageSetup.LeftMargin = xls.CentimetersToPoints(2.2)
        xls.ActiveSheet.PageSetup.RightMargin = xls.CentimetersToPoints(1)
        xls.ActiveSheet.PageSetup.TopMargin = xls.CentimetersToPoints(1)
        xls.ActiveSheet.PageSetup.BottomMargin = xls.CentimetersToPoints(0)
        
        xls.ActiveWindow.Zoom = 90
        
        xls.Range("A1:A1").Select
        'xls.Visible = True
    
        xls.Worksheets(xlsHoja.Name).ExportAsFixedFormat Type:=xlTypePDF, _
        FileName:=xCarpeta & xArchivo & ".pdf", Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    
        xls.ActiveWorkbook.Close savechanges:=False
        xls.Quit
        
'        Pb1.Value = Pb1.Value + Max
        frmVale_Prendas.Refresh
        
        Rs.MoveNext
    Loop
             

    frmVale_Prendas.Visible = False
    Screen.MousePointer = vbDefault
    MsgBox "Proceso Generado Correctamente..", vbInformation, "Vale Prendas PDF"

'    oo.Visible = True
'    Set oo = Nothing

    Exit Sub

AceptarErr:
    MsgBox err.Description, vbCritical
    Screen.MousePointer = 0
End Sub
Private Sub Imprimir_Vale_Excel()
Dim xls As Object, xlsHoja As Object
Dim Linea As Integer, Texto As String, Fecha_Texto As String, Var As String, Max As Double, Cuerpo As Integer, strSQL_Vale2 As String
On Error GoTo AceptarErr
       
    Set xls = CreateObject("Excel.Application")
    xls.Workbooks.Add (-4167) 'Si creo un nuevo libro. xlWBATWorksheet = -4167
    
    Set xlsHoja = xls.Worksheets.Add
    xlsHoja.Name = "Datos"
    xls.Worksheets(xlsHoja.Name).Activate
    xls.Worksheets(xlsHoja.Name).Columns("A:AZ").Font.Name = "Arial"
    xls.Worksheets(xlsHoja.Name).Columns("A:AZ").ColumnWidth = 5.5
    xls.Worksheets(xlsHoja.Name).Columns("A:AZ").Font.Size = 12
    

    strSQL_Vale2 = strSQL_Vale + ",'" & Right(CbVale_Establecimiento.Text, 2) & "'"

    Set Rs = New Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "RH_MUESTRA_TRABAJADORES_PLANILLA_VALE_PRENDAS " + strSQL_Vale2, cCONNECT, 3, 1
        
    Screen.MousePointer = vbHourglass
    Max = (100 / (Rs.RecordCount)) - 0.001
'    Pb1.Value = 0
    frmVale_Prendas.Visible = True
    LblProceso(0).Caption = "COMPLETADO :": LblProceso(1).Caption = ""
    
    Linea = 1
    Cuerpo = 1
    Do While Not Rs.EOF
        
'        LblProceso(0).Caption = "COMPLETADO :  " + Format(Pb1.Value, "##") + " %"
        LblProceso(1).Caption = "TRABAJADOR : " & Rs(2) & " " & Rs(3) & " " & Rs(4)
           
        Fecha_Texto = Format(Rs.Fields("Valido"), "dd") & " de " & UCase(Left(Format(Rs.Fields("Valido"), "mmmm"), 1)) & Mid(Format(Rs.Fields("Valido"), "mmmm"), 2, 100) & " del " & Format(Rs.Fields("Valido"), "yyyy")
        Texto = "Vale de prendas de vestir a favor de " & Rs(2) & " " & Rs(3) & " " & Rs(4)
        Texto = Texto & ", ascendente a la Suma de " & Rs(7) & " (S/. " & Format(Rs(6), "#,##0.00") & "), "
        Texto = Texto & "valido a partir del " & Fecha_Texto & ", en el local ubicado en " & Rs(11)
    
        Var = "A" & CStr(Int((Linea + 4))) & ":" & "N" & CStr(Linea + 4)
        xls.Worksheets(xlsHoja.Name).Range(Var).MergeCells = True
        xls.Worksheets(xlsHoja.Name).Range(Var).Font.FontStyle = "Negrita"
        xls.Worksheets(xlsHoja.Name).Range(Var).HorizontalAlignment = xlCenter
                    
        Var = "A" & CStr(Int((Linea + 7))) & ":" & "N" & CStr(Linea + 13)
        xls.Worksheets(xlsHoja.Name).Range(Var).MergeCells = True
        xls.Worksheets(xlsHoja.Name).Range(Var).VerticalAlignment = xlTop
              
        xls.ActiveSheet.Cells(Linea, 1) = Rs(11): Linea = Linea + 1
        xls.ActiveSheet.Cells(Linea, 1) = "RUC: " + Rs(10): Linea = Linea + 3
        xls.ActiveSheet.Cells(Linea, 1) = "VALE DE PRENDAS DE VESTIR": xls.ActiveSheet.Cells(Linea, 1).Font.Size = 13: Linea = Linea + 3
        
        xls.ActiveSheet.Cells(Linea, 1) = Texto
        xls.ActiveSheet.Cells(Linea, 1).Font.Size = 14
        xls.ActiveSheet.Cells(Linea, 1).WrapText = True
        xls.ActiveSheet.Cells(Linea, 1).HorizontalAlignment = xlJustify

        Linea = Linea + 8
        
        xls.ActiveSheet.Cells(Linea, 14) = "Lima, " & Fecha_Texto: xls.ActiveSheet.Cells(Linea, 14).HorizontalAlignment = xlRight
        Linea = Linea + 5
                    
        Var = "B" & CStr(Int((Linea - 1))) & ":" & "F" & CStr(Linea - 1)
        xls.Worksheets(xlsHoja.Name).Range(Var).Borders(4).Weight = 1
        Var = "I" & CStr(Int((Linea - 1))) & ":" & "M" & CStr(Linea - 1)
        xls.Worksheets(xlsHoja.Name).Range(Var).Borders(4).Weight = 1
        
        Var = "B" & CStr(Int((Linea))) & ":" & "F" & CStr(Linea)
        xls.Worksheets(xlsHoja.Name).Range(Var).MergeCells = True
        Var = "I" & CStr(Int((Linea))) & ":" & "M" & CStr(Linea)
        xls.Worksheets(xlsHoja.Name).Range(Var).MergeCells = True
        
        
        xls.ActiveSheet.Cells(Linea, 2) = "FIRMA DEL EMPLEADOR"
        xls.ActiveSheet.Cells(Linea, 2).HorizontalAlignment = xlCenter
        xls.ActiveSheet.Cells(Linea, 2).Font.FontStyle = "Negrita"
        xls.ActiveSheet.Cells(Linea, 2).Font.Size = 12
        
        xls.ActiveSheet.Cells(Linea, 9) = "FIRMA DEL TRABAJADOR"
        xls.ActiveSheet.Cells(Linea, 9).HorizontalAlignment = xlCenter
        xls.ActiveSheet.Cells(Linea, 9).Font.FontStyle = "Negrita"
        xls.ActiveSheet.Cells(Linea, 9).Font.Size = 12
        
        xls.Worksheets(xlsHoja.Name).Rows(Linea).RowHeight = 17.4
        
        Linea = Linea + 3
        xls.ActiveSheet.Cells(Linea, 1) = "NOTA: CONSUMIR EL VALE ANTES DE CUMPLIR 1 AÑO"
        xls.ActiveSheet.Cells(Linea, 1).HorizontalAlignment = xlLeft
        xls.ActiveSheet.Cells(Linea, 1).Font.FontStyle = "Negrita"
        xls.ActiveSheet.Cells(Linea, 1).Font.Size = 12
        xls.Worksheets(xlsHoja.Name).Rows(Linea).RowHeight = 15.75
        
        If Cuerpo = 1 Then
           Linea = Linea + 5: Cuerpo = 2
        Else
           Cuerpo = 1: Linea = Linea + 2
        End If
        
'        Pb1.Value = Pb1.Value + Max
        frmVale_Prendas.Refresh
        
        Rs.MoveNext
    Loop
     
    
    
    'Orientación de Hoja
    xls.ActiveSheet.PageSetup.Orientation = 1

    'Configuración de márgenes:
    xls.ActiveSheet.PageSetup.LeftMargin = xls.CentimetersToPoints(2.2)
    xls.ActiveSheet.PageSetup.RightMargin = xls.CentimetersToPoints(1)
    xls.ActiveSheet.PageSetup.TopMargin = xls.CentimetersToPoints(1)
    xls.ActiveSheet.PageSetup.BottomMargin = xls.CentimetersToPoints(0)
    
    xls.ActiveWindow.Zoom = 90
    
    xls.Range("A1:A1").Select
    xls.Visible = True
    Set xls = Nothing
    frmVale_Prendas.Visible = False
    Screen.MousePointer = vbDefault
    'MsgBox "Proceso Generado Correctamente..", vbInformation, "Imprimir Vele Prendas"

'    oo.Visible = True
'    Set oo = Nothing

    Exit Sub

AceptarErr:
    MsgBox err.Description, vbCritical
    Screen.MousePointer = 0
End Sub
'Sub Imprimir_CRYSTAL()

'Dim rs As New ADODB.Recordset

'If GridEX1.Row = 0 Then Exit Sub

'Set gvcrRpt = New crtpBoleta

'Call ExecuteSQL(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA " & scod_fabrica & ",'" & Stip_Planilla & "','" & SNum_Corre_Planilla & "'")

'Set rs = GetRecordset(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA '" & Sopcion & "','" & scod_fabrica & "','" & Stip_planilla & "','" & Snum_corre_planilla & "','" & Txt_Centro & "'")

'gvcrRpt.Database.SetDataSource GridEX1.ADORecordset, 3, 1
'gvcrRpt.Database.SetDataSource rs, 3, 1


'frmVisRep.Show vbModal

'End Sub

'Sub imprimir()
'swboleta_mediapagina = True
'Do While wtrabajador = Trabajador
'   if swboleta_mediapagina = true
'       swboleta_mediapagina = False
'   Else
'  swboleta_mediapagina = True
'   End If
'   print_boleta (swboleta_mediapagina)
'End
'End Sub
'
'Sub print_boleta(swBoleta_mediaapgina As Boolean)
'if swBoleta_mediaapgina = false
'   data_boleta()
'Else
'   for hasta la linea de la 1/2 pagina
'      Plin " "
'   Next
'   data_boleta()
'   Plin Char(12)
'End If
'End Sub

Sub data_boleta()

Dim i As Long
Dim vTrabajador As String, sopcion2 As String
Dim NetoaPagar As Double
Dim oRs  As New ADODB.Recordset
Dim bPrimeraBoleta As Boolean
Dim oVaca1 As String, oVaca2 As String, oVaca3  As String, oFila_Descontar As Integer

    bPrimeraBoleta = True

'If GridEX1.Row = 0 Then Exit Sub

    NetoaPagar = 0
    Tipo_Impresion = False
    vcod_trabajador = ""
    
    If Me.Opt_Lista_Codigo Then
        Call lst_cods
    End If
    
    If optcosto.Value = True Then
        sopcion2 = "1"
    Else
        sopcion2 = "2"
    End If

'jjj

    GridEX1.Update

    If GridEX1.RowCount > 0 Then
    
        If Me.Check1.Value = 1 Then
            Cods = ""
            For i = 1 To GridEX1.RowCount
                GridEX1.RowSelected(i) = True
                
                If Right(CmbEstablecimiento, 2) = Left(GridEX1.Value(GridEX1.Columns("ESTABLECIMIENTO").Index), 2) Then
                    If CBool(GridEX1.Value(GridEX1.Columns("sel").Index)) = True Then
                        Cods = Cods + RTrim(GridEX1.Value(GridEX1.Columns("codigo").Index))
                    End If
                End If

            Next i
        Else
            Cods = ""
            
            For i = 1 To GridEX1.RowCount
                GridEX1.RowSelected(i) = True
                
                If Right(CmbEstablecimiento, 2) = Left(GridEX1.Value(GridEX1.Columns("ESTABLECIMIENTO").Index), 2) Then
                    If CBool(GridEX1.Value(GridEX1.Columns("sel").Index)) = True Then
                        Cods = Cods + RTrim(GridEX1.Value(GridEX1.Columns("codigo").Index))
                    End If
                End If

            Next i
        End If
    End If

    Frame3.Visible = False

    sdesfabrica = Trim(DevuelveCampo("select des_fabrica from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
    sruc = Trim(DevuelveCampo("select num_ruc from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
    sdetallefabrica = Trim(DevuelveCampo("select descripcion_area from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))

    Set Rs = GetRecordset(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA '" & sopcion & "','" & scod_fabrica & "','" & Stip_planilla & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & Stip_trabajador & "','" & scod_trabajador & "','" & Cods & "','" & sopcion2 & "','" & Txt_Fin & "'")
    Rs.MoveFirst

    If Rs.RecordCount Then
            
        For i = 1 To Rs.RecordCount
            Set oPrint = New clsPrintFile
            Close #1
'            Open "c:\BOLETA.txt" For Output As #1
            ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
            Open "D:\BOLETA.txt" For Output As #1
            
            ilin = 0
            Plin Chr(15) & " "
            If IIf(CheckImpCeros.Value = Checked, 1, IIf(IsNull(Rs!TOTAL_BOLETA) = True, 0, Rs!TOTAL_BOLETA)) > 0 Then
            
                oVaca1 = "": oVaca2 = "": oVaca3 = ""
                If Len(Trim(Rs!Vaca)) = 37 Then
                   oVaca1 = Trim(Rs!Vaca)
                ElseIf Len(Trim(Rs!Vaca)) = 74 Then
                   oVaca1 = Left(Trim(Rs!Vaca), 37)
                   oVaca2 = Mid(Trim(Rs!Vaca), 38, 37)
                ElseIf Len(Trim(Rs!Vaca)) = 111 Then
                   oVaca1 = Left(Trim(Rs!Vaca), 37)
                   oVaca2 = Mid(Trim(Rs!Vaca), 38, 37)
                   oVaca3 = Mid(Trim(Rs!Vaca), 75, 37)
                End If
            
                If CStr(Trim(GridEX1.Value(GridEX1.Columns("Ano").Index))) & Trim(Rs!semana) < "200744" Then
                    Plin "COTTON BEL E.I.R.L.                                                                               REG.PATRONAL 20342738479#"
                    'Plin "                                                                                                      REG.PATRONAL 20342738479#"
                    Plin "RUC 20342738479                                                    BOLETA DE PAGO                                        " & Rs!Correlativo_Planilla
                Else
                    Plin "" & sdesfabrica
                    Plin "RUC " & sruc & "                                     BOLETA DE PAGO                                        " & "Nro " & Rs!Correlativo_Planilla
                    Plin "" & sdetallefabrica
                End If
    
                Plin "                                                      DS 001 - 98 TR 22 - 01 - 98"
                Plin "-----------------------------------------------------------------------------------------------------------------------------------"
                Plin "MES " & Trim(Rs!Mes_Contable) & IIf(Rs!cod_clase_planilla = "03", "  GRATIFICACION   ", "  PERIODO SEMANAL ") & Trim(Rs!semana) & " DEL " & Trim(Rs!Fec_Inicio) & " AL " & Trim(Rs!Fec_Fin)
                Plin "-----------------------------------------------------------------------------------------------------------------------------------"
                                
                If (Trim(Rs!cod_establecimiento) = "02") Then
                    Plin "CODIGO          APELLIDOS Y NOMBRES             DOC.IDEN     FECHA ING.     FECHA CESE     SALARIO     PUESTO      DIAS TRAB. TARD."
                    Plin UCase(Rs!Tip_Trabajador) & "-" & Trim(Rs!Cod_Trabajador) & "  " & RPad(Trim(Rs!trabajador), 30, " ") & "          " & RPad(Trim(Rs!nro_docide), 8, " ") & "     " & Trim(Rs!fec_ingreso) & "    " & RPad(IIf(IsNull(Rs!fec_cese), "", Trim(Rs!fec_cese)), 12, " ") & "    S/. " & RPad(Trim(Rs!sueldo), 6, " ") & "  " & RPad(Trim(Rs!Ocupacion), 12, " ") & "   " & Trim(Rs!Dias) & "        " & Rs!Tardanza
                Else
                    Plin "CODIGO          APELLIDOS Y NOMBRES             DOC.IDEN     FECHA ING.     FECHA CESE     SALARIO     PUESTO      DIAS TRAB."
                    Plin UCase(Rs!Tip_Trabajador) & "-" & Trim(Rs!Cod_Trabajador) & "  " & RPad(Trim(Rs!trabajador), 30, " ") & "          " & RPad(Trim(Rs!nro_docide), 8, " ") & "     " & Trim(Rs!fec_ingreso) & "    " & RPad(IIf(IsNull(Rs!fec_cese), "", Trim(Rs!fec_cese)), 12, " ") & "    S/. " & RPad(Trim(Rs!sueldo), 6, " ") & "  " & RPad(Trim(Rs!Ocupacion), 12, " ") & "   " & Trim(Rs!Dias) '& "        " & rs!Tardanza
                End If
                                            
                Plin "-----------------------------------------------------------------------------------------------------------------------------------"
                'Plin "CENTRO COSTO         PERIODO VACACIONAL                                   C.U.S.P.P.    AFP"
                'Plin RPad(Trim(rs!COSTO), 20, " ") & RPad(Trim(rs!Vaca), 50, " ") & Trim(rs!cod_cuspp) & "          " & Trim(rs!Descripcion)
                'Plin RPad(Trim(rs!COSTO), 27, " ") & " " & RPad(Trim(rs!Vaca), 52, " ") & " " & RPad(Trim(rs!cod_cuspp), 14, " ") & "" & RPad(Trim(rs!Descripcion), 35, " ") '& " " & RPad(Trim(rs!Categoria), 19, " ")
                Plin "CENTRO COSTO                PERIODO VACACIONAL                      C.U.S.P.P.         AFP"
                'Plin RPad(Trim(rs!COSTO), 30, " ") & RPad(Trim(rs!Vaca), 50, " ") & "    " & Trim(rs!cod_cuspp) & "       " & Trim(rs!Descripcion) & "            " & RPad(Trim(rs!Categoria), 25, " ")
                Plin RPad(Trim(Rs!COSTO), 27, " ") & " " & RPad(Trim(oVaca1), 37, " ") & " " & RPad(Trim(Rs!cod_cuspp), 18, " ") & " " & RPad(Trim(Rs!Descripcion), 35, " ")
                If Len(Trim(oVaca2)) > 0 Then Plin String(27, " ") & " " & RPad(Trim(oVaca2), 37, " ")
                If Len(Trim(oVaca3)) > 0 Then Plin String(27, " ") & " " & RPad(Trim(oVaca3), 37, " ")
                Plin "-----------------------------------------------------------------------------------------------------------------------------------"
                Plin "    REMUNERACIONES                                     DESCUENTOS                   APORTACIONES EMPLEADOR"
                Plin "-----------------------------------------------------------------------------------------------------------------------------------"
                    
                Total_Ingresos = 0
                Total_egresos = 0
                Total_Aportes = 0
        '        NetoaPagar = CDbl(rs!TOTAL_BOLETA)
                If IsNull(Rs!TOTAL_BOLETA) = True Then
                    NetoaPagar = CDbl(0)
                Else
                    NetoaPagar = CDbl(Rs!TOTAL_BOLETA)
                End If
        '        NetoaPagar = IIf(IsNull(rs!TOTAL_BOLETA) = True, CDbl(0), CDbl(rs!TOTAL_BOLETA))
                
                Do While (vcod_trabajador = "" Or UCase(vcod_trabajador) = UCase(Rs!Tip_Trabajador) & UCase(Rs!Cod_Trabajador))
                    'Plin RPad(Trim(IIf(IsNull(RS!descripcion_1), "", RS!descripcion_1)), 20, " ") & LPad(IIf(IsNull(RS!horas), "", RS!horas), 7, " ") & "   " & Format(LPad(IIf(IsNull(RS!importe_1), "", RS!importe_1), 9, " "), "#,###.00") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_2), "", RS!descripcion_2)), 18, " ") & "   " & Format(LPad(IIf(IsNull(RS!importe_2), "", RS!importe_2), 6, " "), "#,###.00") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_3), "", RS!descripcion_3)), 15, " ") & "       " & Format(LPad(IIf(IsNull(RS!importe_3), "", RS!importe_3), 6, " "), "#,###.00")
                    Plin RPad(Trim(IIf(IsNull(Rs!descripcion_1), "", Rs!descripcion_1)), 20, " ") & LPad(IIf(IsNull(Rs!horas), "", Rs!horas), 7, " ") & LPad(IIf(IsNull(Format(Rs!importe_1, "#,###.00")), "", Format(Rs!importe_1, "#,###.00")), 9, " ") & "             " & RPad(Trim(IIf(IsNull(Rs!descripcion_2), "", Rs!descripcion_2)), 18, " ") & "   " & LPad(IIf(IsNull(Format(Rs!importe_2, "#,###.00")), "", Format(Rs!importe_2, "#,###.00")), 6, " ") & "             " & RPad(Trim(IIf(IsNull(Rs!descripcion_3), "", Rs!descripcion_3)), 15, " ") & "       " & LPad(IIf(IsNull(Format(Rs!importe_3, "#,###.00")), "", Format(Rs!importe_3, "#,###.00")), 6, " ")
    
                    ContaFilas_Boleta = ContaFilas_Boleta + 1
                    vcod_trabajador = UCase(Rs!Tip_Trabajador) & Rs!Cod_Trabajador
                    Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(Rs!importe_1), 0, Rs!importe_1))
                    Total_egresos = Total_egresos + CDbl(IIf(IsNull(Rs!importe_2), 0, Rs!importe_2))
                    Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(Rs!importe_3), 0, Rs!importe_3))
                    
                    Rs.MoveNext
                                
                    If Rs.EOF Then
                        Exit Do
                    End If
                    
                    If UCase(vcod_trabajador) = UCase(Rs!Tip_Trabajador) & UCase(Rs!Cod_Trabajador) Then
                        i = i + 1
                    End If
                Loop
                
                Plin ""
                'Plin "TOTAL INGRESOS             " & Format(Total_Ingresos, "#,###.00") & "            TOTAL DESCUENTOS   " & Format(Total_egresos, "#,###.00") & "       TOTAL APORTACIONES   " & Format(Total_Aportes, "#,###.00") & "     NETO A PAGAR  " & Format(NetoaPagar, "#,###.00")
                Plin "TOTAL INGRESOS                " & Format(Total_Ingresos, "#,###.00") & "             TOTAL DESCUENTOS   " & Format(Total_egresos, "#,###.00") & "             TOTAL APORTACIONES  " & Format(Total_Aportes, "#,###.00")
                Plin Space(90) & "NETO A PAGAR   " & Format(NetoaPagar, "#,###.00")
                                
                oFila_Descontar = 4
                If Len(oVaca2) > 0 And Len(oVaca3) = 0 Then
                   oFila_Descontar = 3
                ElseIf Len(oVaca2) > 0 And Len(oVaca3) > 0 Then
                   oFila_Descontar = 2
                End If
                For Aux = ilin To (vNumFilas_Boleta - oFila_Descontar) '- 4)
                    Plin " "
                Next
                
                If vemp = "03" Then
                    Plin "                                  -----------------------------                ----------------------------"
                    Plin "                                         Firma Empleador                             Firma Trabajador"

                    Else
                    Plin "                                  -----------------------------                ----------------------------"
                    Plin "                                         Firma Empleador                             Firma Trabajador"
                End If
'                If vemp = "03" Then
'                    Plin "                                  -----------------------------                ----------------------------"
'                    Plin "                                         Firma Trabajador                             Firma Empleador"
'
'                    Else
'                    Plin "                                  -----------------------------                ----------------------------"
'                    Plin "                                         Firma Trabajador                             Firma Empleador"
'                End If
                
                If bPrimeraBoleta Then
                    Plin ""
                    Plin ""
                    bPrimeraBoleta = False
                End If
                
                If ilin > vNumFilas_Boleta Then
                    Plin Chr(12)
                    Tipo_Impresion = False
                Else
                    If Tipo_Impresion = False Then
                        For Aux = ilin To (vNumFilas_Boleta - 1)
                            Plin " "
                        Next
                        Tipo_Impresion = True
                    Else
                        Plin Chr(12)
                        Tipo_Impresion = False
                    End If
                End If
                        
                Close #1
                'EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\boleta.txt-//-c:\boleta1.txt-//-windows-1252-//-ibm850-//-")
                               
'                oPrint.SendPrint "c:\BOLETA.txt"
                ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
                oPrint.SendPrint "D:\BOLETA.txt"
                Set oPrint = Nothing
            Else
               Rs.MoveNext
            End If
            'Open "c:\BOLETA.txt" For Output As #1
            'Plin " "
            'Close #1
    
            'Open "c:\BOLETA1.txt" For Output As #1
            'Plin " "
            'Close #1
    
            ContaFilas_Boleta = 20
            vcod_trabajador = ""
            NetoaPagar = 0
            
            If Rs.EOF Then
                Exit For
            End If
        Next
        
    End If
End Sub

Sub data_boleta_Empleado()
Dim i As Long
Dim vTrabajador As String, sopcion2 As String
Dim NetoaPagar As Double
Dim Rs As New ADODB.Recordset
Dim oVaca1 As String, oVaca2 As String, oVaca3  As String, oFila_Descontar As Integer
'If GridEX1.Row = 0 Then Exit Sub

    NetoaPagar = 0
    Tipo_Impresion = False
    vcod_trabajador = ""
    
    sdesfabrica = Trim(DevuelveCampo("select des_fabrica from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
    sruc = Trim(DevuelveCampo("select num_ruc from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
    sdetallefabrica = Trim(DevuelveCampo("select descripcion_area from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
    
    If optcosto.Value = True Then
        sopcion2 = "1"
    Else
        sopcion2 = "2"
    End If

    GridEX1.Update
    If GridEX1.RowCount > 0 Then
    
        If Me.Check1.Value = 1 Then
'            Cods = ""
            Cods = ""
            For i = 1 To GridEX1.RowCount
                GridEX1.RowSelected(i) = True
                
                If Right(CmbEstablecimiento, 2) = Left(GridEX1.Value(GridEX1.Columns("ESTABLECIMIENTO").Index), 2) Then
                    If CBool(GridEX1.Value(GridEX1.Columns("sel").Index)) = True Then
                        Cods = Cods + RTrim(GridEX1.Value(GridEX1.Columns("codigo").Index))
                    End If
                End If
            Next i
        Else
            Cods = ""
            For i = 1 To GridEX1.RowCount
                GridEX1.RowSelected(i) = True
                
                If Right(CmbEstablecimiento, 2) = Left(GridEX1.Value(GridEX1.Columns("ESTABLECIMIENTO").Index), 2) Then
                    If CBool(GridEX1.Value(GridEX1.Columns("sel").Index)) = True Then
                        Cods = Cods + RTrim(GridEX1.Value(GridEX1.Columns("codigo").Index))
                    End If
                End If
            Next i
        
        End If
    
    End If

'Set RS = GetRecordset(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA '" & Sopcion & "','" & scod_fabrica & "','" & Stip_Planilla & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & stip_trabajador & "','" & scod_trabajador & "','','" & sopcion2 & "'")
    Set Rs = GetRecordset(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA '" & sopcion & "','" & scod_fabrica & "','" & Stip_planilla & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & Stip_trabajador & "','" & scod_trabajador & "','" & Cods & "','" & sopcion2 & "','" & Txt_Fin & "'")

    Rs.MoveFirst

    If Rs.RecordCount Then

    For i = 1 To Rs.RecordCount
        Set oPrint = New clsPrintFile
        Close #1
'        Open "c:\BOLETA.txt" For Output As #1
        ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
        Open "D:\BOLETA.txt" For Output As #1
        
        ilin = 0
        Plin Chr(15) & " "
        
        If IIf(CheckImpCeros.Value = Checked, 1, IIf(IsNull(Rs!TOTAL_BOLETA) = True, 0, Rs!TOTAL_BOLETA)) > 0 Then
        
            oVaca1 = "": oVaca2 = "": oVaca3 = ""
            If Len(Trim(Rs!Vaca)) = 37 Then
               oVaca1 = Trim(Rs!Vaca)
            ElseIf Len(Trim(Rs!Vaca)) = 74 Then
               oVaca1 = Left(Trim(Rs!Vaca), 37)
               oVaca2 = Mid(Trim(Rs!Vaca), 38, 37)
            ElseIf Len(Trim(Rs!Vaca)) = 111 Then
               oVaca1 = Left(Trim(Rs!Vaca), 37)
               oVaca2 = Mid(Trim(Rs!Vaca), 38, 37)
               oVaca3 = Mid(Trim(Rs!Vaca), 75, 37)
            End If
            
            If CStr(Trim(GridEX1.Value(GridEX1.Columns("Ano").Index))) & Trim(Rs!semana) < "200744" Then
                Plin "COTTON BEL E.I.R.L.                                                                                    REG.PATRONAL 20342738479#"
                Plin "RUC 20342738479                                                BOLETA DE PAGO"
            Else
                Plin "" & sdesfabrica & " "
                Plin "RUC N " & sruc & "                                               BOLETA DE PAGO"
                Plin "" & sdetallefabrica
            End If

            'Plin " MES DEL "
            Plin ""
            Plin "-----------------------------------------------------------------------------------------------------------------------------------"
            'Plin "MES " & Trim(RS!mes_contable) & IIf(RS!cod_clase_planilla = "03", "  GRATIFICACION   ", "  PERIODO MENSUAL ") & Trim(RS!semana) & " DEL " & Trim(RS!Fec_Inicio) & " AL " & Trim(RS!Fec_Fin) & "  IPSS " & RS!autogenerado & "  C.U.S.P.P. " & Trim(RS!cod_cuspp) & " AFP " & Trim(RS!Descripcion)
            Plin " AÑO " & Trim(Rs!ano) & " MES " & Trim(Rs!Mes_Contable) & IIf(Rs!cod_clase_planilla = "03", "  GRATIFICACION   ", "  PERIODO MENSUAL  ") & Trim(Rs!Mes_Contable)
            Plin "-----------------------------------------------------------------------------------------------------------------------------------"
            
            If (Trim(Rs!cod_establecimiento) = "02") Then
            Plin "CODIGO          APELLIDOS Y NOMBRES             DOC.IDEN     FECHA ING.     FECHA CESE     REM. MENSUAL   PUESTO   DIAS TRAB. TARD."
            Plin UCase(Rs!Tip_Trabajador) & "-" & Trim(Rs!Cod_Trabajador) & "  " & RPad(Trim(Rs!trabajador), 30, " ") & "          " & RPad(Trim(Rs!nro_docide), 8, " ") & "     " & Trim(Rs!fec_ingreso) & "    " & RPad(IIf(IsNull(Rs!fec_cese), "", Trim(Rs!fec_cese)), 12, " ") & "    S/. " & RPad(Trim(Rs!sueldo1), 6, " ") & "  " & RPad(Trim(Rs!Ocupacion), 12, " ") & "   " & Trim(Rs!Dias) & "       " & Rs!Tardanza
            Else
            Plin "CODIGO          APELLIDOS Y NOMBRES             DOC.IDEN     FECHA ING.     FECHA CESE     REM. MENSUAL   PUESTO   DIAS TRAB."
            Plin UCase(Rs!Tip_Trabajador) & "-" & Trim(Rs!Cod_Trabajador) & "  " & RPad(Trim(Rs!trabajador), 30, " ") & "          " & RPad(Trim(Rs!nro_docide), 8, " ") & "     " & Trim(Rs!fec_ingreso) & "    " & RPad(IIf(IsNull(Rs!fec_cese), "", Trim(Rs!fec_cese)), 12, " ") & "    S/. " & RPad(Trim(Rs!sueldo1), 6, " ") & "  " & RPad(Trim(Rs!Ocupacion), 12, " ") & "   " & Trim(Rs!Dias) '& "        " & rs!Tardanza
            End If
                        
'            Plin "CODIGO          APELLIDOS Y NOMBRES             DOC.IDEN     FECHA ING.     FECHA CESE     REM. MENSUAL       PUESTO      DIAS TRAB."
'            Plin UCase(rs!Tip_Trabajador) & "-" & Trim(rs!cod_trabajador) & "  " & RPad(Trim(rs!trabajador), 30, " ") & "          " & RPad(Trim(rs!nro_docide), 8, " ") & "     " & Trim(rs!fec_ingreso) & "    " & RPad(IIf(IsNull(rs!fec_cese), "", Trim(rs!fec_cese)), 12, " ") & "    S/. " & RPad(Trim(rs!sueldo1), 6, " ") & " " & RPad(Trim(rs!Ocupacion), 25, " ") & "   " & IIf(Trim(rs!Dias) = 0, "", Trim(rs!Dias))
            Plin "-----------------------------------------------------------------------------------------------------------------------------------"
            Plin "CENTRO COSTO                PERIODO VACACIONAL                      C.U.S.P.P.         AFP                    SITUACION ESPECIAL "
            'Plin RPad(Trim(rs!COSTO), 30, " ") & RPad(Trim(rs!Vaca), 50, " ") & "    " & Trim(rs!cod_cuspp) & "       " & Trim(rs!Descripcion) & "            " & RPad(Trim(rs!Categoria), 25, " ")
            Plin RPad(Trim(Rs!COSTO), 27, " ") & " " & RPad(Trim(oVaca1), 37, " ") & "   " & RPad(Trim(Rs!cod_cuspp), 18, " ") & " " & RPad(Trim(Rs!Descripcion), 22, " ") & " " & RPad(Trim(Rs!Categoria), 19, " ")
            If Len(Trim(oVaca2)) > 0 Then Plin String(27, " ") & " " & RPad(Trim(oVaca2), 37, " ")
            If Len(Trim(oVaca3)) > 0 Then Plin String(27, " ") & " " & RPad(Trim(oVaca3), 37, " ")
            Plin "___________________________________________________________________________________________________________________________________"
            Plin "    REMUNERACIONES                                     DESCUENTOS                   APORTACIONES EMPLEADOR"
            Plin "___________________________________________________________________________________________________________________________________"
                
            Total_Ingresos = 0
            Total_egresos = 0
            Total_Aportes = 0
            NetoaPagar = CDbl(IIf(IsNull(Rs!TOTAL_BOLETA) = True, 0, Rs!TOTAL_BOLETA))
            'll
            Do While (vcod_trabajador = "" Or vcod_trabajador = UCase(Rs!Tip_Trabajador) & Rs!Cod_Trabajador)
                'Plin RPad(Trim(IIf(IsNull(rs!descripcion_1), Space(20), rs!descripcion_1)), 21, Space(20)) & LPad(IIf(IsNull(rs!horas) Or Trim(rs!horas) = 0, Space(7), rs!horas), 7, Space(7)) & LPad(IIf(IsNull(rs!importe_1), "", rs!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_2), Space(18), rs!descripcion_2)), 18, Space(18)) & Space(2) & LPad(IIf(IsNull(rs!importe_2), "", rs!importe_2), 7, "") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_3), "", rs!descripcion_3)), 15, " ") & LPad(IIf(IsNull(rs!importe_3), "", rs!importe_3), 6, " ")
                
                'Plin RPad(Trim(IIf(IsNull(RS!descripcion_1), "", RS!descripcion_1)), 20, " ") & LPad(IIf(IsNull(RS!horas) Or Trim(RS!horas) = 0, "", RS!horas), 7, " ") & LPad(IIf(IsNull(RS!importe_1), "", RS!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_2), "", RS!descripcion_2)), 18, " ") & Space(2) & LPad(IIf(IsNull(RS!importe_2), "", RS!importe_2), 6, " ") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_3), "", RS!descripcion_3)), 15, " ") & LPad(IIf(IsNull(RS!importe_3), "", RS!importe_3), 6, " ")
                
                Plin RPad(Trim(IIf(IsNull(Rs!descripcion_1), "", Rs!descripcion_1)), 20, " ") & LPad(IIf(IsNull(Rs!horas) Or Trim(Rs!horas) = 0, "", Rs!horas), 7, " ") & LPad(IIf(IsNull(Format(Rs!importe_1, "#,###.00")), "", Format(Rs!importe_1, "#,###.00")), 9, " ") & "             " & RPad(Trim(IIf(IsNull(Rs!descripcion_2), "", Rs!descripcion_2)), 18, " ") & Space(2) & LPad(IIf(IsNull(Format(Rs!importe_2, "#,###.00")), "", Format(Rs!importe_2, "#,###.00")), 6, " ") & "             " & RPad(Trim(IIf(IsNull(Rs!descripcion_3), "", Rs!descripcion_3)), 15, " ") & LPad(IIf(IsNull(Format(Rs!importe_3, "#,###.0")), "", Format(Rs!importe_3, "#,###.00")), 6, " ")
                ContaFilas_Boleta = ContaFilas_Boleta + 1
                vcod_trabajador = UCase(Rs!Tip_Trabajador) & Rs!Cod_Trabajador
                Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(Rs!importe_1), 0, Rs!importe_1))
                Total_egresos = Total_egresos + CDbl(IIf(IsNull(Rs!importe_2), 0, Rs!importe_2))
                Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(Rs!importe_3), 0, Rs!importe_3))

                Rs.MoveNext
                            
                If Rs.EOF Then
                    Exit Do
                End If
                
                If vcod_trabajador = UCase(Rs!Tip_Trabajador) & Rs!Cod_Trabajador Then
                    i = i + 1
                End If
            Loop
            
            Plin ""
            Plin "TOTAL INGRESOS               " & Total_Ingresos & "              TOTAL DESCUENTOS   " & Total_egresos & "        TOTAL APORTACIONES  " & Total_Aportes & "     NETO A PAGAR  " & NetoaPagar
            'Plin ""
            'Plin ""
            oFila_Descontar = 4
            If Len(Trim(oVaca2)) > 0 And Len(Trim(oVaca3)) = 0 Then
               oFila_Descontar = 3
            ElseIf Len(Trim(oVaca2)) > 0 And Len(Trim(oVaca3)) > 0 Then
               oFila_Descontar = 2
            End If
            For Aux = ilin To (vNumFilas_Boleta - oFila_Descontar) '- 4)
                Plin " "
            Next
            
            Plin "                                  -----------------------------                ----------------------------"
            Plin "                                         Firma Empleador                             Firma Trabajador      "
            'Plin "                                         Firma Trabajador                             Firma Empleador      "
            
            'Plin "NOTA: El trabajador que suscribe, deja constancia que las horas extras que laboro son voluntarias"
            Plin " "
            
            If ilin > vNumFilas_Boleta Then
                Plin Chr(12)
                Tipo_Impresion = False
            Else
                If Tipo_Impresion = False Then
                    For Aux = ilin To (vNumFilas_Boleta - 1)
                        Plin " "
                    Next
                    Tipo_Impresion = True
                Else
                    Plin Chr(12)
                    Tipo_Impresion = False
                End If
            End If
            
            Close #1

            ContaFilas_Boleta = 20
            vcod_trabajador = ""
            NetoaPagar = 0
            
            'EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\boleta.txt-//-c:\boleta1.txt-//-windows-1252-//-ibm850-//-")
                           
'            oPrint.SendPrint "c:\BOLETA.txt"
            ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
            oPrint.SendPrint "D:\BOLETA.txt"
            Set oPrint = Nothing
         Else
            Rs.MoveNext
         End If
        'Open "c:\BOLETA.txt" For Output As #1
        'Plin " "
        'Close #1
    
        'Open "c:\BOLETA1.txt" For Output As #1
        'Plin " "
        'Close #1

        If Rs.EOF Then
            Exit For
        End If
    Next

    End If
End Sub
'
'Sub data_boleta_hialpesa_Obreros1()
'
'vTrabajador = ""
'
'Set rs = GetRecordset(cCONNECT, "rh_genera_boleta_hialpesa '" & Stip_planilla & "','" & scod_fabrica & "','" & Snum_corre_planilla & "'")
'rs.MoveFirst
'
'If rs.RecordCount Then
'    Set oPrint = New clsPrintFile
'    Close #1
'    Open "c:\BOLETA.txt" For Output As #1
'    Plin Chr(15) & " "
'
'    For i = 1 To rs.RecordCount
'        'CABECERA
'        If vTrabajador <> Trim(rs!Codigo) Then
'            cadena = ""
'
'            If vTrabajador <> "" Then
'                Plin Chr(12)
'            End If
'
'            Call Pinta_Cabecera
'
'        End If
'
'        'IMPORTES
'        If Trim(rs!concepto) = "101" Then
'            cadena = cadena & Space(4) & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'        Else
'            cadena = cadena & Space(12)
'        End If
'
'        cadena = cadena & Space(16)
'
'        If Trim(rs!concepto) = "109" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        Else
'            cadena = cadena & Space(8)
'        End If
'
'        If Trim(rs!concepto) = "111" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "110" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "150" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "136" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "151" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "137" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "107" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "108" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "123" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "115" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        Plin cadena
'        cadena = ""
'
'        If Trim(rs!concepto) = "117" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "118" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "113" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "112" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "116" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        If Trim(rs!concepto) = "121" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        If Trim(rs!concepto) = "102" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "152" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        If Trim(rs!concepto) = "138" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        If Trim(rs!concepto) = "103" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "195" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        If Trim(rs!concepto) = "120" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        Plin cadena
'
'        If Trim(rs!concepto) = "192" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "196" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "132" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "133" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "134" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "140" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "190" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        Plin cadena
'
'        'RETENCIONES
'        If Trim(rs!concepto) = "202" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "304" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "301" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "303" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "413" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "412" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "419" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "408" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "403" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "420" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        Plin cadena
'        cadena = ""
'
'        If Trim(rs!concepto) = "410" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "422" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "402" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        Plin cadena
'
'        'CONTRIBUCIONES PATRONALES
'        If Trim(rs!concepto) = "501" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "505" Then
'            cadena = cadena & Left(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'        If Trim(rs!concepto) = "504" Then
'            cadena = cadena & Right(Trim(rs!importe) & Space(8), 8)
'            vTrabajador = Trim(rs!Codigo)
'            rs.MoveNext
'            If vTrabajador <> Trim(rs!Codigo) Then Call Pinta_Cabecera
'            If rs.EOF Then Exit For
'        End If
'
'        Plin cadena
'
'        rs.MoveNext
'
'        If rs.EOF Then
''            Plin cadena
'            Exit For
'        End If
'    Next
'    Close #1
'    oPrint.SendPrint "c:\BOLETA.txt"
'    Set oPrint = Nothing
'End If
'
'End Sub

'Sub Pinta_Cabecera()
'Plin ""
'Plin Trim(rs!Codigo) & Trim(rs!trabajador) & Trim(rs!categoria) & Trim(rs!des_ocupacion) & _
'        Trim(rs!autogenerado) & Trim(rs!cod_cuspp) & Trim(rs!cod_cencost) & Space(5) & Trim(rs!fec_ingreso) & _
'        Trim(rs!sueldo_hora)
'
'Plin Trim(rs!dias) & Trim(rs!horas) & Trim(rs!horas25) & "/" & Trim(rs!horas35) & Trim(rs!horasfer) & Trim(rs!horasdes) & _
'        IIf(CDbl(rs!noctteje10) = 0, "", Trim(rs!noctteje10)) & IIf(CDbl(rs!nocthila10) = 0, "", Trim(rs!nocthila10)) & _
'        IIf(CDbl(rs!noctteje23) = 0, "", Trim(rs!noctteje23)) & IIf(CDbl(rs!nocthila23) = 0, "", Trim(rs!nocthila23)) & _
'        Trim(rs!Desmedi) & Trim(rs!subsid1) & Trim(rs!subsid2)
'End Sub

Sub data_boleta_hialpesa_Obreros()
Dim oo As Object
Dim sopcion2 As String
On Error GoTo errDAta

    If Me.Opt_Lista_Codigo Then
        Call lst_cods
    End If
    
    If optestablecimiento.Value = True Then
        sopcion2 = "1"
    ElseIf optcosto.Value = True Then
        sopcion2 = "2"
    Else
        sopcion2 = "3"
    End If
    
    strSQL = "rh_genera_boleta_hialpesa '" & sopcion & "','" & Stip_planilla & "','" & scod_fabrica & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & Stip_trabajador & "','" & scod_trabajador & "','" & Txt_Inicio & "','" & Txt_Fin & "','" & scod_trabajador & "','" & sopcion2 & "'"
    'strSql = "rh_genera_boleta_hialpesa_obreros_textiles '" & Sopcion & "','" & Stip_planilla & "','" & scod_fabrica & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & stip_trabajador & "','" & sCod_trabajador & "','" & Txt_Inicio & "','" & Txt_Fin & "','" & sCod_trabajador & "','" & sopcion2 & "'"
    
    'Set rs = GetRecordset(cCONNECT, "rh_genera_boleta_hialpesa '" & Sopcion & "','" & stip_trabajador & "','" & scod_fabrica & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & stip_trabajador & "','" & sCod_trabajador & "','" & Txt_Inicio & "','" & Txt_Fin & "'")
    
    Set oo = CreateObject("excel.application")
    'oo.Workbooks.Open App.Path & "\RptBoletaHialpesa_planilla.XLT"
    oo.Workbooks.Open App.Path & "\RptBoletaHialpesa.XLT"
    
    'oo.Visible = False
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQL, cCONNECT
    'oo.Run "REPORTE", strSql, cCONNECT, scod_fabrica, sMes, sano
    
    'oo.Workbooks.Close
    Set oo = Nothing
    Exit Sub
errDAta:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Sub data_boleta_hialpesa_Empleados()
Dim Cadena As String
Dim i As Long
Dim vTrabajador As String
Dim Rs As New ADODB.Recordset
Tipo_Impresion = False
Dim vNumFilas_Boleta As Integer
Dim Total_Ingresos As Double
Dim Total_egresos As Double
Dim Total_Aportes As Double
Dim NetoaPagar As Double
Dim SLINEA1 As String
Dim SLINEA2 As String, sopcion2 As String
Dim RegT    As Integer

    vTrabajador = ""
    vNumFilas_Boleta = 47
    ContaFilas_Boleta = 20
    
    If optestablecimiento.Value = True Then
        sopcion2 = "1"
    ElseIf optcosto.Value = True Then
        sopcion2 = "2"
    Else
        sopcion2 = "3"
    End If
    
    Set Rs = GetRecordset(cCONNECT, "rh_genera_boleta_hialpesa '" & sopcion & "','" & Stip_trabajador & "','" & scod_fabrica & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & Stip_trabajador & "','" & scod_trabajador & "','" & Txt_Inicio & "','" & Txt_Fin & "','','" & sopcion2 & "'")

    Set oPrint = New clsPrintFile
    Close #1
'    Open "c:\BOLETA.txt" For Output As #1
    ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
    Open "D:\BOLETA.txt" For Output As #1
    'Open "c:\BOLETA.txt" For Binary Access Write As #1
    'Plin Chr(27) + "@"
    Plin Chr(27) & "C" & Chr(51)
    Rs.MoveFirst

If Rs.RecordCount Then
    For i = 1 To Rs.RecordCount
        RegT = Rs!Reg
        ilin = 0
        Total_Ingresos = 0#
        Total_egresos = 0#
        Total_Aportes = 0#
        NetoaPagar = 0#
        
        Plin Chr(15) & " "
    
        If UCase(vTrabajador) <> UCase(Trim(Rs!codigo)) Then
            Cadena = " "
            Plin " "
            Plin Space(20) & RPad(Trim(Rs!DCategoria), 35, " ") & Space(25) & MonthName(Rs!mes) & Space(15) & RTrim(Rs!ano)
            Plin " "
            Plin Space(3) & Trim(Rs!codigo) & Space(10) & RPad(Trim(Rs!trabajador), 35, " ") & Space(8) & Rs!fec_ingreso & Space(12) & Rs!des_ocupacion
            'Plin " "
            Plin " "
            Plin " "
            Plin RPad(Trim(Rs!autogenerado), 20, " ") & Space(3) & RPad(Trim(Rs!cod_cuspp), 17, " ") & RPad(Trim(Rs!Categoria), 11, " ") & Space(7) & AlExp(Rs!sueldo_Mensual, 10) & Space(8) & AlExp(Rs!Cod_Cuenta_Deposito, 15) & Space(3) & "CREDITO"
            Plin " "
            Plin " "
            Plin " "
            Plin Space(3) & RPad(Trim(Rs!fec_cese), 10, " ") & Space(7) & RPad(Trim(Rs!Desafp), 25, " ") & Space(14) & RTrim(Rs!cod_Cencost) & Space(12) & IIf(IsNull(Rs!Fec_Inicio_Vacaciones), " ", "DEL " & Format(Rs!Fec_Inicio_Vacaciones, "dd/mm/yy") & "AL" & Format(Rs!Fec_Fin_Vacaciones, "dd/mm/yy"))
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            
            If RegT >= 22 Then
            Else
                Plin " "
            End If
        End If
        
        vcod_trabajador = UCase(Trim(Rs!codigo))

        Do While (vcod_trabajador = "" Or UCase(vcod_trabajador) = UCase(Rs!codigo))

            ContaFilas_Boleta = ContaFilas_Boleta + 1
            
            If RegT >= 22 Then
            Else
                If Rs!concepto = "301" Then
                    Plin " "
                End If
                If Rs!concepto = "501" Then
                    Plin " "
                End If
            End If
            
            If Left(Rs!concepto, 1) = "1" Then
                If RTrim(Rs!concepto) = "101" Then
                    Plin Space(3) & RPad(Trim(Rs!Des_Concepto), 38, " ") & Space(0) & RTrim(Str(Rs!Dias)) & " DIAS-" & LTrim(Str(Rs!horas)) & Space(3) & AlExp(Rs!importe, 10)
                Else
                    Plin Space(3) & RPad(Trim(Rs!Des_Concepto), 38, " ") & Space(0) & IIf(AlExp(Rs!horas, 9) = 0, Space(9), AlExp(Rs!horas, 9)) & Space(6) & AlExp(Rs!importe, 10)
                End If
                
                Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(Rs!importe), 0, Rs!importe))
            End If

            If Left(Rs!concepto, 1) = "2" Or Left(Rs!concepto, 1) = "3" Or Left(Rs!concepto, 1) = "4" Then
                Plin Space(3) & RPad(Trim(Rs!Des_Concepto), 40, " ") & Space(30) & AlExp(Rs!importe, 10)
                Total_egresos = Total_egresos + CDbl(IIf(IsNull(Rs!importe), 0, Rs!importe))
            End If

            If Left(Rs!concepto, 1) = "5" Then
               Plin Space(3) & RPad(Trim(Rs!Des_Concepto), 40, " ") & Space(47) & AlExp(Rs!importe, 10)
               Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(Rs!importe), 0, Rs!importe))
            End If
            
            vcod_trabajador = UCase(Rs!codigo)
            SLINEA1 = UCase(Rs!Linea1)
            SLINEA2 = UCase(Rs!Linea2)

            Rs.MoveNext

            If Rs.EOF Then
                Exit Do
            End If
            
            If vcod_trabajador = UCase(Rs!codigo) Then
                i = i + 1
            End If
        Loop

        Plin " "

        If RegT >= 22 Then
        Else
            Plin " "
        End If

        Plin Space(3) & "TOTAL GENERAL                                        " & AlExp(CDbl(Total_Ingresos), 10) & Space(7) & AlExp(CDbl(Total_egresos), 10) & Space(9) & AlExp(CDbl(Total_Aportes), 8)
        
        If RegT >= 22 Then
        Else
            Plin " "
            Plin " "
            Plin " "
        End If

        NetoaPagar = Total_Ingresos - Total_egresos
        Plin Space(55) & "  NETO A PAGAR                       " & AlExp(CDec(NetoaPagar), 8)
        
        For Aux = ilin To (vNumFilas_Boleta - 4)
            Plin " "
        Next

        Plin Space(3) & RTrim(SLINEA1)
        Plin Space(3) & RTrim(SLINEA2)
        Plin " "
        Plin " "
       
        Plin Chr(12)
'        If ilin > vNumFilas_Boleta Then
'            Plin Chr(12)
'            Tipo_Impresion = False
'        Else
'            If Tipo_Impresion = False Then
'                For Aux = ilin To (vNumFilas_Boleta - 1)
'                    Plin " "
'                Next
'                Tipo_Impresion = True
'                Plin Chr(12)
'                Tipo_Impresion = False
'            End If
'        End If
        If Rs.EOF Then
            Exit For
        End If
    Next
    Close #1

'    EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\boleta.txt-//-c:\boleta1.txt-//-windows-1252-//-ibm850-//-")
    EjecBatch (vRuta & "\ChangeEncode.exe -//-d:\boleta.txt-//-d:\boleta1.txt-//-windows-1252-//-ibm850-//-")

'    oPrint.SendPrint "c:\BOLETA.txt"
    ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
    oPrint.SendPrint "D:\BOLETA.txt"
    Set oPrint = Nothing
        
    ContaFilas_Boleta = 20
    vcod_trabajador = ""
    NetoaPagar = 0
        'Open "c:\BOLETA.txt" For Output As #1
        'Plin " "
        'Close #1
    
        'Open "c:\BOLETA1.txt" For Output As #1
        'Plin " "
        'Close #1
    End If
End Sub

''''''
Sub Resumen_Oficial()
Dim Cadena As String
Dim i As Long
Dim vConcepto As String
Dim Rs As New ADODB.Recordset
Tipo_Impresion = False
Dim vNumFilas_Boleta As Integer
Dim Total_Ingresos As Double
Dim Total_egresos As Double
Dim Total_Aportes As Double
Dim NetoaPagar As Double
Dim SLINEA1 As String
Dim SLINEA2 As String
Dim RegT    As Integer

    vConcepto = ""
    vNumFilas_Boleta = 47
    ContaFilas_Boleta = 20
    ContaFilas_Resumen = 0
    
    Set Rs = GetRecordset(cCONNECT, "Rh_Muestra_Totales_Centro_Costo '" & scod_fabrica & "','" & sAno & "','" & sMes & "','" & Stip_planilla & "','','N','','" & vusu & "'")
    
    Set oPrint = New clsPrintFile
    Close #1
    Open "c:\Resumen.txt" For Output As #1
    'Plin Chr(27) & "C" & Chr(53)
    Plin Chr(27) & "C" & Chr(52)
    
    Rs.MoveFirst
    
    If Rs.RecordCount Then

    'For i = 1 To rs.RecordCount
    Do While Not Rs.EOF
    
        RegT = Rs!Nro
        vConcepto = UCase(Trim(Rs!COSTO))
        ilin = 0
        Total_Ingresos = 0#
        Total_egresos = 0#
        Total_Aportes = 0#
        NetoaPagar = 0#
        
        Plin Chr(15) & " "
        '''
            Plin " "
            If Trim(Rs!COSTO) = "" Then
                Plin Space(15) & "*** TOTAL GENERAL *** " & Space(47) & MonthName(Rs!mes) & Space(15) & RTrim(Rs!año)
            Else
                Plin Space(10) & "*** TOTALES POR CENTRO DE COSTO *** " & Space(35) & MonthName(Rs!mes) & Space(15) & RTrim(Rs!año)
            End If
  
            Plin " "
            Plin Space(20) & RPad(Trim(Rs!COSTO), 40, " ")
            'Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            
            ContaFilas_Resumen = 0
        Do While vConcepto = UCase(Trim(Rs!COSTO))
                 
                sconcepto1 = UCase(Trim(Rs!COSTO))
                ContaFilas_Resumen = ContaFilas_Resumen + 1
                RegT = Rs!Nro
        
                If RTrim(Rs!Tip_Concepto) = "2" Then
                    Plin " "
                End If
                If Left(RTrim(Rs!concepto), 3) = "501" Then
                    Plin " "
                End If
            
            If Left(Rs!Tip_Concepto, 1) = "1" Then
                If RTrim(Rs!Tip_Concepto) = "1" Then
                    Plin Space(5) & AlExp(Rs!concepto, 38) & Space(17) & AlExp(Rs!importe, 10)
                    Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(Rs!importe), 0, Rs!importe))
                End If
            End If
          
                If Left(Rs!Tip_Concepto, 1) = "2" Or Left(Rs!Tip_Concepto, 1) = "3" Or Left(Rs!Tip_Concepto, 1) = "4" Then
                    Plin Space(5) & RPad(Trim(Rs!concepto), 40, " ") & Space(32) & AlExp(Rs!importe, 10)
                    Total_egresos = Total_egresos + CDbl(IIf(IsNull(Rs!importe), 0, Rs!importe))
                End If
                If Left(Rs!Tip_Concepto, 1) = "5" Then
                   Plin Space(5) & RPad(Trim(Rs!concepto), 40, " ") & Space(51) & AlExp(Rs!importe, 10)
                   Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(Rs!importe), 0, Rs!importe))
                End If
            
          
             
                        
            If Rs.EOF Then Exit Do
                        
            'If vConcepto = Trim(rs!Costo) Then
            '    i = i + 1
            'End If
            
            If ContaFilas_Resumen = "25" Then
            MsgBox Str(ilin) + vConcepto
               For Aux = ilin To (vNumFilas_Boleta - 2)
                    Plin " "
                    x = 1
               Next
                If x = 1 Then
                    Plin " "
                    Plin " "
                    Plin " "
                    Plin " "
                    Plin Chr(12)
                End If
                
                ContaFilas_Resumen = 0
                x = 0
                vNumFilas_Boleta = 47
                ilin = 0
                Aux = 0
                'Plin " " ''OJO
                'Plin " "
                 Plin Chr(15) & " "
            Plin " "
            If Trim(Rs!COSTO) = "" Then
                Plin Space(15) & "*** TOTAL GENERAL *** " & Space(47) & MonthName(Rs!mes) & Space(15) & RTrim(Rs!año)
            Else
                Plin Space(10) & "*** TOTALES POR CENTRO DE COSTO *** " & Space(35) & MonthName(Rs!mes) & Space(15) & RTrim(Rs!año)
            End If
  
            Plin " "
            Plin Space(20) & RPad(Trim(Rs!COSTO), 40, " ")
            'Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            Plin " "
End If
            Rs.MoveNext
            If Rs.EOF Then
                Exit Do
              End If
        Loop
        'If sconcepto1 = "" Then
        '    vNumFilas_Boleta = 37
        'Else
        '    vNumFilas_Boleta = 35
        'End If
        
         'For Aux = ilin To (vNumFilas_Boleta - 4)
         '   Plin " "
         '   X = 1
         'Next
         
            Plin Space(3) & "  TOTAL                                                  " & AlExp(CDbl(Total_Ingresos), 10) & Space(7) & AlExp(CDbl(Total_egresos), 10) & Space(11) & AlExp(CDbl(Total_Aportes), 8)
            NetoaPagar = Total_Ingresos - Total_egresos
            NetoaPagarPatron = Total_Ingresos + Total_Aportes
            Plin Space(55) & "  TOTAL A PAGAR                          " & AlExp(CDec(NetoaPagar), 10)
            Plin Space(55) & "  TOTAL GASTO                            " & AlExp(CDec(NetoaPagarPatron), 10)
            Plin "   NRO DE TRABAJADORES    :" & RegT
            vNumFilas_Boleta = 47
            If vConcepto = "" Then
                For Aux = ilin To (vNumFilas_Boleta - 4)
                Plin " "
                x = 1
                Next
            Else
                For Aux = ilin To (vNumFilas_Boleta)
                Plin " "
                x = 1
                Next
            End If
            If x = 1 Then
                Plin Chr(12)
            End If
        
        'If RegT >= 22 Then
        'Else
        '    Plin " "
        'End If
        'Plin " "
        'If RegT >= 22 Then
        'Else
        '    Plin " "
        '    Plin " "
        '    Plin " "
        'End If
        'NetoaPagar = Total_Ingresos - Total_egresos
        'Plin Space(55) & "  Total A Pagar                       " & AlExp(CDec(NetoaPagar), 8)
        
        'For Aux = ilin To (vNumFilas_Boleta - 4)
        '    Plin " "
        'Next
        'Plin " "
        'Plin " "
        'Plin " "
        'Plin " "
       
        'Plin Chr(12)
        
        If Rs.EOF Then
            Exit Do
        End If
        
    Loop
    
    Close #1
    oPrint.SendPrint "c:\Resumen.txt"
    Set oPrint = Nothing

    ContaFilas_Resumen = 25
    vcod_trabajador = ""
    NetoaPagar = 0
    
End If
End Sub

Sub data_boleta_CottonHialpesa()
Dim i As Long
Dim A As Long
Dim vTrabajador As String, sopcion2 As String
Dim NetoaPagar As Double
Dim Rs As New ADODB.Recordset
Dim RSAUX As New ADODB.Recordset
'If GridEX1.Row = 0 Then Exit Sub
Dim Fecha As String
Fecha = Format(Date, " dd - mm - yyyy")

'12/12/2006
Dim M As String
M = Left(Right(Date, 7), 2)
Dim dia As String
dia = Left(Date, 2)
Dim anio As String
anio = Right(Date, 4)

Dim Cadena As String

NetoaPagar = 0
Tipo_Impresion = False
vcod_trabajador = ""

If optcosto.Value = True Then
    sopcion2 = "1"
Else
    sopcion2 = "2"
End If

Set Rs = GetRecordset(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA '" & sopcion & "','" & scod_fabrica & "','" & Stip_planilla & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & Stip_trabajador & "','" & scod_trabajador & "','','" & sopcion2 & "'")
Rs.MoveFirst

If Rs.RecordCount Then
      'Set RSAUX = GetRecordset(cCONNECT, "select * FROM   DBO.CN_DEVUELVE_SUBSIDIOS ( '" & Stip_planilla & "', '" & scod_fabrica & "' , '" & Snum_corre_planilla & "' ,'" & stip_trabajador & "'  , '" & sCod_trabajador & "')")
      'MsgBox (RSAUX.RecordCount)
        
    For i = 1 To Rs.RecordCount
    
        Set RSAUX = GetRecordset(cCONNECT, "select * FROM   DBO.CN_DEVUELVE_SUBSIDIOS ( '" & Stip_planilla & "', '" & scod_fabrica & "' , '" & Snum_corre_planilla & "' ,'" & Stip_trabajador & "'  , '" & scod_trabajador & "')")
    
        Set oPrint = New clsPrintFile
        Close #1
'        Open "c:\BOLETA.txt" For Output As #1
        Open "D:\BOLETA.txt" For Output As #1
        ilin = 0
        Plin Chr(15) & " "
        Plin "                              CONSTANCIA DE PAGO DE SUBSIDIO ESSALUD ( D.S Nº 029-84-PCM)                                          "
        Plin "                                    SEMANA Nª " & Rs!semana & "  del " & Rs!Fec_Inicio & " al " & Rs!Fec_Fin & "                   "
        'Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        'Plin "Lugar y Fecha:  Zarate, " & fecha & "   " & mes
        'Plin "Lugar y Fecha:  Zarate, " & dia & " de " & mes & " del  " & anio
        If CStr(Trim(GridEX1.Value(GridEX1.Columns("Ano").Index))) & Trim(Rs!semana) < "200744" Then
        Plin "EMPLEADOR    :  COTTON BEL E.I.R.L.                                                                    REG.PATRONAL 20342738479#"
        Else
        Plin "EMPLEADOR    :  HILANDERIA DEL ALGODON PERUANO S.A.                                                    REG.PATRONAL 20418108151#"
        End If
        
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin " CODIGO                                         TRABAJADOR                    FECHA INGRESO            DOCUMENTO DE IDENTIDAD      "
        Plin " " & RPad(UCase(Rs!Tip_Trabajador) & "-" & Trim(Rs!Cod_Trabajador), 20, "") & " " & Space(32) & " " & RPad(Trim(Rs!trabajador), 35, " ") & " " & Space(2) & " " & RPad(Trim(Rs!fec_ingreso), 10, " ") & " " & Space(18) & " " & RPad(Trim(Rs!nro_docide), 8, " ") & "  "
        'cadena = cadena & "--> " & UCase(rs!tip_trabajador) & "-" & Trim(rs!cod_trabajador)
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin " OCUPACION                                 AREA/SECCION/DEPARTAMENTO                                           CUSPP               "
        'Plin " " & Trim(rs!Ocupacion) & "                        " & RPad(Trim(rs!COSTO), 30, " ") & "                                      " & Trim(rs!cod_cuspp) & ""
        Plin " " & RPad(Trim(Rs!Ocupacion), 20, "") & " " & Space(28) & " " & RPad(Trim(Rs!COSTO), 30, " ") & " " & Space(29) & " " & Trim(Rs!cod_cuspp) & ""
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin "      Motivo                                                                                Certificado de Incapacidad"
        

        For A = 1 To RSAUX.RecordCount
        Plin "      " & Trim(RSAUX!DES_SUBSIDO) & " del " & Trim(RSAUX!FEC_INICIO_SUBSIDIO) & " AL  " & Trim(RSAUX!FEC_FIN_SUBSIDIO) & "                                     " & Trim(RSAUX!NRO_CITT) & "  "
        RSAUX.MoveNext
        Next
       
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin "      INGRESOS                                      EGRESOS                   "
        'Plin "-----------------------------------------------------------------------------------------------------------------------------------"
            
        Total_Ingresos = 0
        Total_egresos = 0
        Total_Aportes = 0
        NetoaPagar = CDbl(Rs!TOTAL_BOLETA)
        
        Do While (vcod_trabajador = "" Or vcod_trabajador = UCase(Rs!Tip_Trabajador) & Rs!Cod_Trabajador)
            'Plin RPad(Trim(IIf(IsNull(rs!descripcion_1), Space(20), rs!descripcion_1)), 21, Space(20)) & LPad(IIf(IsNull(rs!horas) Or Trim(rs!horas) = 0, Space(7), rs!horas), 7, Space(7)) & LPad(IIf(IsNull(rs!importe_1), "", rs!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_2), Space(18), rs!descripcion_2)), 18, Space(18)) & Space(2) & LPad(IIf(IsNull(rs!importe_2), "", rs!importe_2), 7, "") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_3), "", rs!descripcion_3)), 15, " ") & LPad(IIf(IsNull(rs!importe_3), "", rs!importe_3), 6, " ")

            Plin RPad(Trim(IIf(IsNull(Rs!descripcion_1), "", Rs!descripcion_1)), 20, " ") & LPad(IIf(IsNull(Rs!horas) Or Trim(Rs!horas) = 0, "", Rs!horas), 7, " ") & LPad(IIf(IsNull(Rs!importe_1), "", Rs!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(Rs!descripcion_2), "", Rs!descripcion_2)), 18, " ") & Space(2) & LPad(IIf(IsNull(Rs!importe_2), "", Rs!importe_2), 6, " ")

            ContaFilas_Boleta = ContaFilas_Boleta + 1
            vcod_trabajador = UCase(Rs!Tip_Trabajador) & Rs!Cod_Trabajador
            Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(Rs!importe_1), 0, Rs!importe_1))
            Total_egresos = Total_egresos + CDbl(IIf(IsNull(Rs!importe_2), 0, Rs!importe_2))
            Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(Rs!importe_3), 0, Rs!importe_3))

            Rs.MoveNext
                        
            If Rs.EOF Then
                Exit Do
            End If
            If vcod_trabajador = UCase(Rs!Tip_Trabajador) & Rs!Cod_Trabajador Then
                i = i + 1
            End If
        Loop
        
        Plin ""
        Plin "    TOTAL INGRESOS               " & Total_Ingresos & "             TOTAL EGRESOS        " & Total_egresos & "            NETO A PAGAR  " & NetoaPagar
         
        For Aux = ilin To (vNumFilas_Boleta - 7)
            Plin " "
        Next
        Plin "VºBº-Conste por el presente documento haber recibido conforme el monto del subsidio que concede ESSALUD de acuerdo a esta liquidacion"
        Plin "               "
        Plin "                                  -----------------------------                ----------------------------"
        Plin "                                         Firma Trabajador                             Firma Empleador"
        Plin " "
        
        If ilin > vNumFilas_Boleta Then
            Plin Chr(12)
            Tipo_Impresion = False
        Else
            If Tipo_Impresion = False Then
                For Aux = ilin To (vNumFilas_Boleta - 1)
                    Plin " "
                Next
                Tipo_Impresion = True
            Else
                Plin Chr(12)
                Tipo_Impresion = False
            End If
        End If
        
        Close #1

        ''EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\boleta.txt-//-c:\boleta1.txt-//-windows-1252-//-ibm850-//-")
        
        'EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\boleta.txt-//-c:\boleta1.txt-//-windows-1252-//-ibm850-//-")
                       
'        oPrint.SendPrint "c:\BOLETA.txt"
        ''CAMBIA A UNIDAD "D" POR POLITICAS EN SOPORTE - EMACHA - 05/01/2021
        oPrint.SendPrint "D:\BOLETA.txt"
        Set oPrint = Nothing
       
        'Open "c:\BOLETA.txt" For Output As #1
        'Plin " "
        'Close #1
    
        'Open "c:\BOLETA1.txt" For Output As #1
        'Plin " "
        'Close #1
        
        ContaFilas_Boleta = 20
        vcod_trabajador = ""
        NetoaPagar = 0
        If Rs.EOF Then
            Exit For
        End If
    Next
End If
End Sub

Sub ObtenerMes(ByVal sMes As String)
    Select Case sMes
        Case "01"
            mes = "Enero"
        Case "02"
            mes = "Febrero"
        Case "03"
            mes = "Marzo"
        Case "04"
            mes = "Abril"
        Case "05"
            mes = "Mayo"
        Case "06"
            mes = "Junio"
        Case "07"
            mes = "Julio"
        Case "08"
            mes = "Agosto"
        Case "09"
            mes = "Septiembre"
        Case "10"
            mes = "Octubre"
        Case "11"
            mes = "Noviembre"
        Case "12"
            mes = "Diciembre"
    End Select
End Sub

Sub Planilla_Resumen_Obreros()
Dim oo As Object
On Error GoTo errDAta

    strSQL = "rh_genera_boleta_hialpesa_Agrupado '" & sopcion & "','" & Stip_planilla & "','" & Txtcod_Fabrica & "','" & Snum_corre_planilla & "'"

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptBoletaHialpesaResumen.XLT"
    
    'oo.Visible = False
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQL, cCONNECT
    'oo.Workbooks.Close
    Set oo = Nothing
    
    Exit Sub
errDAta:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Sub ReporteSUBSI2()
Dim Rs As New ADODB.Recordset
Dim oo As Object
On Error GoTo ErrorImpresion
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\rptDetalleSubsidioFormato2.XLT"
    
    Dim adors As ADODB.Recordset
    Set adors = CargarRecordSetDesconectado("EXEC RH_DETALLE_REMUNERACIONES_SUBSIDIOS '" & Snum_corre_planilla & "','" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "', '" & Mid(GridEX1.Value(GridEX1.Columns("codigo").Index), 1, 1) & "', '" & Mid(GridEX1.Value(GridEX1.Columns("codigo").Index), 3, 4) & "' ", cCONNECT)
    oo.Visible = True
    oo.Run "REPORTE", "", adors
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
   
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub ReporteSUBSI()
Dim Rs As New ADODB.Recordset
Dim oo As Object
Dim sEmpresa As String
On Error GoTo ErrorImpresion

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptDetalleSubsidio.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.Value(GridEX1.Columns("codigo").Index), GridEX1.Value(GridEX1.Columns("apellido_paterno").Index), GridEX1.Value(GridEX1.Columns("apellido_materno").Index), GridEX1.Value(GridEX1.Columns("nombre_trabajador").Index), GridEX1.Value(GridEX1.Columns("fec_ingreso").Index), GridEX1.Value(GridEX1.Columns("cod_cenCost").Index), GridEX1.Value(GridEX1.Columns("descripcion").Index), Stip_planilla, Snum_corre_planilla, GridEX1.Value(GridEX1.Columns("cod_fabrica").Index), Mid(GridEX1.Value(GridEX1.Columns("codigo").Index), 1, 1), Mid(GridEX1.Value(GridEX1.Columns("codigo").Index), 3, 4), cCONNECT, sEmpresa
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub TxtCod_GotFocus()
    SelectionText TxtCod
End Sub

Private Sub TxtCod_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If IsNumeric(TxtCod.Text) And Len(RTrim(TxtCod.Text)) > 0 Then
            TxtCod.Text = LPad(TxtCod, 4, "0")
        End If

        Dim strSQL As String
        strSQL = "select count(cod_trabajador) from tg_operario where " & _
        " cod_fabrica='" & Txtcod_Fabrica.Text & "' and " & _
        " tip_trabajador='" & TxtTip_Trabajador.Text & "' and " & _
        " cod_trabajador = '" & TxtCod.Text & "' "
        
        If DevuelveCampo(strSQL, cCONNECT) = 0 Then
            Aviso "Codigo Inválido o Inexistente ", 2
            SelectionText TxtCod
            Exit Sub
        Else
            lstCods.AddItem TxtCod
            TxtCod.Text = ""
            TxtCod.SetFocus
        End If
    End If
End Sub

Sub lst_cods()
Dim i As Integer
    If lstCods.ListCount <= 0 Then
        Aviso "Debe seleccionar " & Me.Opt_Lista_Codigo.Caption, 1
        Exit Sub
    End If
    
    Cods = ""
    
    For i = 0 To lstCods.ListCount - 1
        lstCods.ListIndex = i
        Cods = Cods & lstCods.Text
        If i <> lstCods.ListCount - 1 Then
            Cods = Cods & ","
        End If
    Next
End Sub

Private Sub lstCods_DblClick()
    lstCods.RemoveItem lstCods.ListIndex
End Sub

Private Sub Fill_Establicimiento()
Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT COD_ESTABLECIMIENTO CODIGO, DES_ESTABLECIMIENTO DESCRIPCION FROM RH_ESTABLECIMIENTOS"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    CmbEstablecimiento.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            CmbEstablecimiento.AddItem !codigo & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If CmbEstablecimiento.ListCount > 0 Then CmbEstablecimiento.ListIndex = 0
    Set rstAux = Nothing
End Sub

Sub Imprimir_EPS()
On Error GoTo ErrorImpresion

    Dim Rs As ADODB.Recordset
    Set Rs = GetRecordset(cCONNECT, " EXEC RH_MUESTRA_DESCUENTOS_EPS '" & sAno & "', '" & sMes & "', " & Snum_corre_planilla & "")
    
    Dim oo As Object
 
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RH_DescuentosEPS.XLT"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", Rs, sAno, sMes
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

