VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_ShowPlanilla_Consulta_Extra 
   Caption         =   "Consulta De Planilla"
   ClientHeight    =   8820
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12435
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8820
   ScaleWidth      =   12435
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   6495
      Left            =   30
      TabIndex        =   35
      Top             =   1620
      Width           =   12375
      Begin GridEX20.GridEX GridEX1 
         Height          =   5775
         Left            =   45
         TabIndex        =   36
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
         Column(1)       =   "Frm_ShowPlanilla_Consulta_Extra.frx":0000
         Column(2)       =   "Frm_ShowPlanilla_Consulta_Extra.frx":010C
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowPlanilla_Consulta_Extra.frx":01B0
         FormatStyle(2)  =   "Frm_ShowPlanilla_Consulta_Extra.frx":02E8
         FormatStyle(3)  =   "Frm_ShowPlanilla_Consulta_Extra.frx":0398
         FormatStyle(4)  =   "Frm_ShowPlanilla_Consulta_Extra.frx":044C
         FormatStyle(5)  =   "Frm_ShowPlanilla_Consulta_Extra.frx":0524
         FormatStyle(6)  =   "Frm_ShowPlanilla_Consulta_Extra.frx":05DC
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowPlanilla_Consulta_Extra.frx":06BC
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2115
      Left            =   30
      TabIndex        =   5
      Top             =   60
      Width           =   12375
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
         TabIndex        =   23
         Top             =   870
         Visible         =   0   'False
         Width           =   4485
         Begin VB.TextBox TxtCod 
            Height          =   285
            Left            =   540
            TabIndex        =   25
            Top             =   210
            Width           =   990
         End
         Begin VB.ListBox lstCods 
            Height          =   645
            ItemData        =   "Frm_ShowPlanilla_Consulta_Extra.frx":0894
            Left            =   2040
            List            =   "Frm_ShowPlanilla_Consulta_Extra.frx":0896
            TabIndex        =   24
            Top             =   180
            Width           =   2325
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
            TabIndex        =   28
            Top             =   975
            Width           =   2760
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
            TabIndex        =   27
            Top             =   255
            Width           =   225
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "COD"
            Height          =   195
            Left            =   120
            TabIndex        =   26
            Top             =   255
            Width           =   345
         End
      End
      Begin VB.OptionButton Opt_Trabajador 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton Opt_Costo 
         Caption         =   "Centro De costo"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   960
         Width           =   1455
      End
      Begin VB.OptionButton Opt_Todos 
         Caption         =   "Todos"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   3120
         MaxLength       =   1
         TabIndex        =   18
         Text            =   "E"
         Top             =   555
         Width           =   420
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   3600
         MaxLength       =   4
         TabIndex        =   17
         Top             =   555
         Width           =   780
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   4440
         TabIndex        =   16
         Top             =   555
         Width           =   3105
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3120
         MaxLength       =   3
         TabIndex        =   15
         Text            =   "002"
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   3840
         TabIndex        =   14
         Text            =   "HIALPESA"
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   3120
         MaxLength       =   10
         TabIndex        =   13
         Top             =   960
         Width           =   1335
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   4440
         TabIndex        =   12
         Top             =   960
         Width           =   3135
      End
      Begin VB.OptionButton Opt_Rango 
         Caption         =   "Rango"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox Txt_Inicio 
         Height          =   285
         Left            =   3120
         MaxLength       =   4
         TabIndex        =   10
         Top             =   1320
         Width           =   780
      End
      Begin VB.TextBox Txt_Fin 
         Height          =   285
         Left            =   4440
         MaxLength       =   4
         TabIndex        =   9
         Top             =   1320
         Width           =   780
      End
      Begin VB.OptionButton Opt_Lista_Codigo 
         Caption         =   "Lista Codigos"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   1650
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Seleccionar  Todos "
         Height          =   375
         Left            =   8400
         TabIndex        =   7
         Top             =   1680
         Width           =   2295
      End
      Begin VB.CheckBox CheckImpCeros 
         Caption         =   "Imprimir Boletas en cero"
         Height          =   435
         Left            =   8400
         TabIndex        =   6
         Top             =   1170
         Width           =   2475
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   10800
         TabIndex        =   20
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
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   2205
         TabIndex        =   33
         Top             =   540
         Width           =   810
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   2445
         TabIndex        =   32
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label2 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   1800
         TabIndex        =   31
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Desde"
         Height          =   195
         Left            =   2280
         TabIndex        =   30
         Top             =   1320
         Width           =   465
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Hasta"
         Height          =   195
         Left            =   3960
         TabIndex        =   29
         Top             =   1320
         Width           =   420
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   3030
      TabIndex        =   34
      Top             =   8205
      Width           =   5460
      _ExtentX        =   9631
      _ExtentY        =   953
      Custom          =   $"Frm_ShowPlanilla_Consulta_Extra.frx":0898
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1270
      ControlHeigth   =   520
      ControlSeparator=   110
   End
   Begin VB.PictureBox frmVale_Prendas 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   300
      ScaleHeight     =   1185
      ScaleWidth      =   4905
      TabIndex        =   0
      Top             =   6705
      Visible         =   0   'False
      Width           =   4935
      Begin VB.PictureBox Pb1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         ScaleHeight     =   255
         ScaleWidth      =   4605
         TabIndex        =   1
         Top             =   600
         Width           =   4635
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
         TabIndex        =   4
         Top             =   960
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
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   45
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000006&
         X1              =   0
         X2              =   5640
         Y1              =   240
         Y2              =   240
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
         TabIndex        =   2
         Top             =   45
         Width           =   2520
      End
   End
End
Attribute VB_Name = "Frm_ShowPlanilla_Consulta_Extra"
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
    
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    FunctButt1.FunctionsUser = sSeguridad
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
       
        Case "RESUMEN"
            If GridEX1.RowCount = 0 Then Exit Sub
            Reporte
        
        Case "CONSULTAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_Consulta_Conceptos_Extra.Txt_Codigo = GridEX1.Value(GridEX1.Columns("CODIGO").Index)
            Frm_Consulta_Conceptos_Extra.Txt_Trabajador = GridEX1.Value(GridEX1.Columns("APELLIDO_PATERNO").Index) + " " + GridEX1.Value(GridEX1.Columns("APELLIDO_MATERNO").Index) + " " + GridEX1.Value(GridEX1.Columns("NOMBRE_TRABAJADOR").Index)
            Frm_Consulta_Conceptos_Extra.DTPicker1 = GridEX1.Value(GridEX1.Columns("Fec_Ingreso").Index)
            Frm_Consulta_Conceptos_Extra.Txt_Codigocosto = GridEX1.Value(GridEX1.Columns("Cod_CenCost").Index)
            Frm_Consulta_Conceptos_Extra.scod_fabrica = Txtcod_Fabrica
            
            Frm_Consulta_Conceptos_Extra.Txt_CentroCosto = GridEX1.Value(GridEX1.Columns("Descripcion").Index)
            Frm_Consulta_Conceptos_Extra.Txt_Cod_Clase_Planilla = GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index)
            Frm_Consulta_Conceptos_Extra.Txt_Clase_Planilla = GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index)
            
            Frm_Consulta_Conceptos_Extra.Stip_planilla = Stip_planilla
            Frm_Consulta_Conceptos_Extra.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
            Frm_Consulta_Conceptos_Extra.Stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1)
            Frm_Consulta_Conceptos_Extra.Snum_corre_planilla = Snum_corre_planilla
            Frm_Consulta_Conceptos_Extra.mostrar
            Frm_Consulta_Conceptos_Extra.Show 1
               
        Case "HORIZONTAL"
                
                ReporteHorizontal
            
'        Case "BOLETAPDF"
'            If MsgBox("¿Desea Convertir en PDF las Boletas de los Trabajadores?", vbQuestion + vbYesNo, "Pregunta") = vbYes Then
'                Call BoletaPDF
'            End If
                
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

    strSQL = "RH_MUESTRA_TRABAJADORES_PLANILLA_EXTRA '" & sopcion & "','" & Stip_planilla & "','" & Snum_corre_planilla & "','" & Txtcod_Fabrica & "','" & TxtTip_Trabajador & _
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
            mostrar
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
    oo.Workbooks.Open vRuta & "\Rpt_ImprimePlanillaHorizontalExtra.xlt"
    oo.Visible = True

    oo.Run "Reporte", cCONNECT, "RH_Muestra_Detalle_Planilla_Horizontal_Extra '" & Txtcod_Fabrica.Text & "','" & TxtTip_Trabajador.Text & "','" & Snum_corre_planilla & "'", GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index), GridEX1.Value(GridEX1.Columns("Ano").Index), GridEX1.Value(GridEX1.Columns("Mes").Index), GridEX1.Value(GridEX1.Columns("Descripcion_Clase_Planilla").Index)
    Screen.MousePointer = 0

    oo.Visible = True
    Set oo = Nothing

    Exit Sub

AceptarErr:
    MsgBox err.Description, vbCritical
    Screen.MousePointer = 0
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


