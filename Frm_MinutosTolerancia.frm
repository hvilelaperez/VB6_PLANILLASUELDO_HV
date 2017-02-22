VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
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
   ScaleHeight     =   8790
   ScaleWidth      =   12375
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2115
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   12375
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
         MaxLength       =   8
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
            ItemData        =   "Frm_ShowPlanilla_Consulta.frx":0000
            Left            =   2040
            List            =   "Frm_ShowPlanilla_Consulta.frx":0002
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
      Left            =   1440
      TabIndex        =   2
      Top             =   8160
      Width           =   8220
      _ExtentX        =   14499
      _ExtentY        =   953
      Custom          =   $"Frm_ShowPlanilla_Consulta.frx":0004
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1270
      ControlHeigth   =   520
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   1560
      Width           =   12375
      Begin VB.Frame Frame3 
         Caption         =   "Impresion Ordena por"
         Height          =   1485
         Left            =   3765
         TabIndex        =   34
         Top             =   1800
         Visible         =   0   'False
         Width           =   5325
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
            Left            =   1920
            TabIndex        =   37
            Top             =   270
            Width           =   1485
         End
         Begin VB.OptionButton opttrabajador 
            Caption         =   "Trabajador"
            Height          =   345
            Left            =   3540
            TabIndex        =   36
            Top             =   270
            Width           =   1425
         End
         Begin FunctionsButtons.FunctButt FunctButt4 
            Height          =   510
            Left            =   1470
            TabIndex        =   35
            Top             =   720
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_ShowPlanilla_Consulta.frx":022F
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
            Custom          =   $"Frm_ShowPlanilla_Consulta.frx":02C6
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
         Column(1)       =   "Frm_ShowPlanilla_Consulta.frx":035D
         Column(2)       =   "Frm_ShowPlanilla_Consulta.frx":0469
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowPlanilla_Consulta.frx":050D
         FormatStyle(2)  =   "Frm_ShowPlanilla_Consulta.frx":0645
         FormatStyle(3)  =   "Frm_ShowPlanilla_Consulta.frx":06F5
         FormatStyle(4)  =   "Frm_ShowPlanilla_Consulta.frx":07A9
         FormatStyle(5)  =   "Frm_ShowPlanilla_Consulta.frx":0881
         FormatStyle(6)  =   "Frm_ShowPlanilla_Consulta.frx":0939
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowPlanilla_Consulta.frx":0A19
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
Dim Mes As String
Public Snum_corre_planilla As String
Public Stip_Planilla As String
Public scod_fabrica As String
Public stip_trabajador As String
Public scod_trabajador As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public Sopcion As String
Public SANO    As String
Public SMES    As String
Public fSubsidioS  As String
Public fSubsidioM  As String
Public NetoaPagarPatron As Double
Public sFlg_Gratificacion As String
Dim X As Integer
Dim sconcepto1 As String
Dim iRowAnterior As Long
Dim iColAnterior As Long
Dim bCargaGRid As Boolean
Dim bClickColSelec As Boolean


Dim oPrint As LibraryVB.clsPrintFile
Dim ContaFilas_Boleta As Integer, vcod_trabajador As String
Dim ContaFilas_Resumen As Integer
Dim Total_Ingresos As Double, Total_egresos As Double, Total_Aportes As Double
Dim Tipo_Impresion As Boolean, Aux As Integer

Dim Cadena As String
Dim I As Long
Dim vTrabajador As String
Dim RS As New ADODB.Recordset
Dim Scosto As String

Dim sdesfabrica As String
Dim sruc As String
Dim sdetallefabrica As String

Dim Cods As String

Private Sub Check1_Click()
If GridEX1.RowCount > 0 Then
   
   For I = 1 To GridEX1.RowCount
    
    If Check1.Value = 1 Then
      GridEX1.RowSelected(I) = True
      GridEX1.Value(GridEX1.Columns("sel").Index) = 1
      'GridEX1.RowSelected(GridEX1.Value(GridEX1.Columns("sel").Index)) = True
     
     Else
      GridEX1.RowSelected(I) = True
      GridEX1.Value(GridEX1.Columns("sel").Index) = 0
    End If
     
   Next I



End If

End Sub

Private Sub Form_Load()
vNumFilas_Boleta = 30
ContaFilas_Boleta = 20
ContaFilas_Resumen = 0
vcod_trabajador = ""
Total_Ingresos = 0
Total_egresos = 0
Total_Aportes = 0


Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

FunctButt1.FunctionsUser = sSeguridad
End Sub

Private Sub imprimir_boleta()
       
    scod_fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
    stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1)
    scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
    
    If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "04" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Or GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "03" And GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) = "001" Then
        'Imprimir_CRYSTAL
        If TxtTip_Trabajador = "O" And scod_fabrica = "001" Then
        Call data_boleta
        End If
        If TxtTip_Trabajador = "E" And scod_fabrica = "001" Then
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
    
    Frm_Consulta_Conceptos.Stip_Planilla = Stip_Planilla
    Frm_Consulta_Conceptos.scod_trabajador = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
    Frm_Consulta_Conceptos.stip_trabajador = Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1)
    Frm_Consulta_Conceptos.Snum_corre_planilla = Snum_corre_planilla
    Frm_Consulta_Conceptos.mostrar
    Frm_Consulta_Conceptos.Show 1
Case "OFICIAL"
        If GridEX1.RowCount = 0 Then Exit Sub
        'If GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index) = "01" Then
            If Txtcod_Fabrica = "001" And Stip_Planilla = "O" Then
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
Case "SALIR"
    Unload Me
End Select
End Sub
'llena grilla  de consulta
Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
    If Me.Opt_Lista_Codigo Then
        Call lst_cods
    End If

    strSQL = "RH_MUESTRA_TRABAJADORES_PLANILLA '" & Sopcion & "','" & Stip_Planilla & "','" & Snum_corre_planilla & "','" & Txtcod_Fabrica & "','" & TxtTip_Trabajador & _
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
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
Private Sub GridEX1_Click()

'On Error Resume Next
    Dim ColIndex As Long
    Dim oRowData As JSRowData
    Dim SGRUPO As String
    Dim iRow As Long
    Dim I As Long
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
    Open "C:\Boleta.txt" For Output As #1
    
    Plin Chr(15) & "   "
    Plin "     "
    Plin "     "
    Plin "     "
    Plin "     "
    Plin "     "
    
    sNomPartida = IMPRIME_CAB_DOCSALIDA
    IMPRIME_DET_DOCSALIDA sNomPartida
    
    Close #1
    oPrint.SendPrint "c:\Boleta.txt"
    Set oPrint = Nothing
    IMPRIMIR_DOCSALIDA = True
End Function

Function IMPRIME_CAB_DOCSALIDA() As String
Dim RsPro As ADODB.Recordset, RS As ADODB.Recordset
Dim strCadena As String
Dim varDescripcion As String
Dim sOrden As String
Dim iespacios As Long

    Set RsPro = New ADODB.Recordset
    RsPro.ActiveConnection = cCONNECT
    RsPro.CursorLocation = adUseClient
    RsPro.CursorType = adOpenStatic
    strSQL = "RH_MUESTRA_CABECERA_BOLETA '" & scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & "','" & Snum_corre_planilla & "','" & Stip_Planilla & "'"
    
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
Dim RS As ADODB.Recordset
Dim Rsdes As ADODB.Recordset
Dim RsPatr As ADODB.Recordset
Dim varNroReg As Integer
Dim NroReg As Integer
Dim NumTotReg As Integer
Dim strCadena As String
Dim StrTotal As String
Dim varObserv As Integer
Dim varObserv1 As String
Dim I As Integer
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

Set RS = New ADODB.Recordset
RS.ActiveConnection = cCONNECT
RS.CursorLocation = adUseClient
RS.CursorType = adOpenStatic

RS.Open "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS '" & Stip_Planilla & "','" & Snum_corre_planilla & "','002','" & stip_trabajador & "','" & scod_trabajador & "','1'"


Set Rsdes = New ADODB.Recordset
Rsdes.ActiveConnection = cCONNECT
Rsdes.CursorLocation = adUseClient
Rsdes.CursorType = adOpenStatic

Rsdes.Open "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS '" & Stip_Planilla & "','" & Snum_corre_planilla & "','002','" & stip_trabajador & "','" & scod_trabajador & "','2'"



Set RsPatr = New ADODB.Recordset
RsPatr.ActiveConnection = cCONNECT
RsPatr.CursorLocation = adUseClient
RsPatr.CursorType = adOpenStatic

RsPatr.Open "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS '" & Stip_Planilla & "','" & Snum_corre_planilla & "','002','" & stip_trabajador & "','" & scod_trabajador & "','5'"

iMaxLen = 86

If RS.RecordCount Then
    varNroReg = 1
    NroReg = 1
    xLinea2 = 1
    xLinea3 = 1
    RS.MoveFirst
    vExcede = 0
    
    'xLinea2 = Rsdes.RecordCount
    'xLinea3 = RsPatr.RecordCount
    RS.MoveFirst
    If Rsdes.RecordCount <> 0 Then Rsdes.MoveFirst
    If RsPatr.RecordCount <> 0 Then RsPatr.MoveFirst
    
    For I = 1 To RS.RecordCount
        strCadena = Space(10) & AlExp(RS!Descripcion, 20) & Space(5) & AlExp(RS!Importe, 8)
        Linea2 = Space(6) & AlExp(Rsdes!Descripcion, 20) & Space(5) & AlExp(Rsdes!Importe, 8)
        Linea3 = Space(6) & AlExp(RsPatr!Descripcion, 20) & Space(5) & AlExp(RsPatr!Importe, 8)
       
        TotIngresos = TotIngresos + RS!Importe
        
        If Rsdes.RecordCount <> 0 Then
            If xLinea2 = Rsdes.RecordCount Then
                  strCadena = strCadena
            Else
                strCadena = strCadena + Linea2
                TotDescuentos = TotDescuentos + Rsdes!Importe
                Rsdes.MoveNext
                xLinea2 = xLinea2 + 1
            End If
        End If
        
        If RsPatr.RecordCount <> 0 Then
            If xLinea3 = RsPatr.RecordCount Then
                strCadena = strCadena
            Else
                strCadena = strCadena + Linea3
                TotPatrones = TotPatrones + RsPatr!Importe
                RsPatr.MoveNext
                xLinea3 = xLinea3 + 1
            End If
        End If
       
         
        Plin strCadena
        nreg = nreg + 1

        
        RS.MoveNext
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

'Private Sub GridEX1_AfterColEdit(ByVal ColIndex As Integer)
'
'AfterColEdit_Prendas (ColIndex)
''If ColIndex = GridEX1.Columns("sel").Index Then
''GridEX1.Value(GridEX1.Columns("sel").Index) = 1
''Else
''GridEX1.Value(GridEX1.Columns("sel").Index) = 0
''End If
'
'End Sub

'Sub AfterColEdit_Prendas(ByVal ColIndex As Integer)
'
'Dim ssql As String
'On Error GoTo Error_Handler
'Dim oGroup As GridEX20.JSGroup
'
''Select Case ColIndex
''Case Is = GridEX1.Columns("Sel").Index
''End Select
'
'Exit Sub
'
'Resume
'
'Error_Handler:
'
'  errores Err.Number
'
'  If ColIndex = GridEX1.Columns("Sel").Index Then
'     GridEX1.Value(GridEX1.Columns("sel").Index) = 0
'  End If
'End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)

  Select Case ColIndex

    Case Is = GridEX1.Columns("SEL").Index
      Cancel = False
    ' Case Is = GridEX1.Columns("Pre_Unitario").Index
    ' Cancel = False
    ' CargarPrecio

    End Select



End Sub

'Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
'
'End Sub
'Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
'
'End Sub

Private Sub Opt_Costo_Click()
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
Sopcion = "3"
FraRelacion.Visible = False
End Sub

Private Sub Opt_Lista_Codigo_Click()
    Sopcion = "5"
    FraRelacion.Visible = True
End Sub

Private Sub Opt_Rango_Click()
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
Txt_Inicio = ""
Txt_Fin = ""
Txt_Centro = ""
Txt_Descosto = ""
Sopcion = "4"
Txt_Inicio.SetFocus
FraRelacion.Visible = False
End Sub

Private Sub Opt_Todos_Click()
Sopcion = "1"
FraRelacion.Visible = False
End Sub

Private Sub Opt_Trabajador_Click()
Txt_Centro = ""
Txt_Descosto = ""
Sopcion = "2"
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
Dim RS As New ADODB.Recordset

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
Set RS = Nothing
End Sub


Public Sub BuscaCosto(opcion As String)
Dim rstAux As ADODB.Recordset
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_CentroCosto '" & opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Txtcod_Fabrica & "'"
    
    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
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
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Centro De costo (" & opcion & ")"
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
    ErrorHandler Err, "Reporte"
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
    MsgBox Err.Description, vbCritical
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

Dim I As Long
Dim vTrabajador As String, sopcion2 As String
Dim NetoaPagar As Double
Dim RS As New ADODB.Recordset
Dim bPrimeraBoleta As Boolean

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
    Else
       Cods = ""
        For I = 1 To GridEX1.RowCount
              GridEX1.RowSelected(I) = True
              If CBool(GridEX1.Value(GridEX1.Columns("sel").Index)) = True Then
                Cods = Cods + RTrim(GridEX1.Value(GridEX1.Columns("codigo").Index))
              End If
        Next I
    
    End If

End If


Frame3.Visible = False


 sdesfabrica = Trim(DevuelveCampo("select des_fabrica from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
 sruc = Trim(DevuelveCampo("select num_ruc from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))
 sdetallefabrica = Trim(DevuelveCampo("select descripcion_area from tg_empresa where cod_fabrica = '" & scod_fabrica & "'", cCONNECT))

Set RS = GetRecordset(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA '" & Sopcion & "','" & scod_fabrica & "','" & Stip_Planilla & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & stip_trabajador & "','" & scod_trabajador & "','" & Cods & "','" & sopcion2 & "','" & Txt_Fin & "'")
RS.MoveFirst

If RS.RecordCount Then
        
    For I = 1 To RS.RecordCount
        Set oPrint = New clsPrintFile
        Close #1
        Open "c:\BOLETA.txt" For Output As #1
    
        ilin = 0
        Plin Chr(15) & " "
        If CStr(Trim(GridEX1.Value(GridEX1.Columns("Ano").Index))) & Trim(RS!semana) < "200744" Then
        Plin "COTTON BEL E.I.R.L.                                                                               REG.PATRONAL 20342738479#"
        'Plin "                                                                                                      REG.PATRONAL 20342738479#"
        Plin "RUC 20342738479                                                    BOLETA DE PAGO                                        " & RS!Correlativo_Planilla
        Else
        Plin "" & sdesfabrica
        Plin "RUC " & sruc & "                                     BOLETA DE PAGO                                        " & "Nro " & RS!Correlativo_Planilla
        Plin "" & sdetallefabrica
        End If
        
        
        Plin "                                                      DS 001 - 98 TR 22 - 01 - 98"
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin "MES " & Trim(RS!Mes_Contable) & IIf(RS!cod_clase_planilla = "03", "  GRATIFICACION   ", "  PERIODO SEMANAL ") & Trim(RS!semana) & " DEL " & Trim(RS!Fec_Inicio) & " AL " & Trim(RS!Fec_Fin)
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin "CODIGO          APELLIDOS Y NOMBRES             DOC.IDEN     FECHA ING.     FECHA CESE     SALARIO     PUESTO      DIAS TRAB."
        Plin UCase(RS!Tip_Trabajador) & "-" & Trim(RS!cod_trabajador) & "  " & RPad(Trim(RS!trabajador), 30, " ") & "          " & RPad(Trim(RS!nro_docide), 8, " ") & "     " & Trim(RS!fec_ingreso) & "    " & RPad(IIf(IsNull(RS!fec_cese), "", Trim(RS!fec_cese)), 12, " ") & "    S/. " & RPad(Trim(RS!sueldo), 6, " ") & "  " & RPad(Trim(RS!Ocupacion), 12, " ") & "   " & Trim(RS!dias)
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin "CENTRO COSTO         PERIODO VACACIONAL                         C.U.S.P.P.              AFP"
        Plin RPad(Trim(RS!COSTO), 20, " ") & RPad(Trim(RS!Vaca), 50, " ") & Trim(RS!cod_cuspp) & "          " & Trim(RS!Descripcion)
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin "    REMUNERACIONES                                     DESCUENTOS                   APORTACIONES EMPLEADOR"
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
            
        Total_Ingresos = 0
        Total_egresos = 0
        Total_Aportes = 0
        NetoaPagar = CDbl(RS!total_boleta)
        
        Do While (vcod_trabajador = "" Or UCase(vcod_trabajador) = UCase(RS!Tip_Trabajador) & UCase(RS!cod_trabajador))
            'Plin RPad(Trim(IIf(IsNull(rs!descripcion_1), "", rs!descripcion_1)), 20, " ") & LPad(IIf(IsNull(rs!horas) Or rs!horas = 0, "", rs!horas), 7, " ") & Format(LPad(IIf(IsNull(rs!importe_1), "", rs!importe_1), 9, " "), "#,###.00") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_2), "", rs!descripcion_2)), 18, " ") & Format(LPad(IIf(IsNull(rs!importe_2), "", rs!importe_2), 6, " "), "###.00") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_3), "", rs!descripcion_3)), 15, " ") & LPad(IIf(IsNull(rs!importe_3), "", rs!importe_3), 6, " ")
            Plin RPad(Trim(IIf(IsNull(RS!descripcion_1), "", RS!descripcion_1)), 20, " ") & LPad(IIf(IsNull(RS!horas), "", RS!horas), 7, " ") & LPad(IIf(IsNull(RS!importe_1), "", RS!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_2), "", RS!descripcion_2)), 18, " ") & LPad(IIf(IsNull(RS!importe_2), "", RS!importe_2), 6, " ") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_3), "", RS!descripcion_3)), 15, " ") & "      " & Format(LPad(IIf(IsNull(RS!importe_3), "", RS!importe_3), 6, " "), "#,###.00")
           
           
            ContaFilas_Boleta = ContaFilas_Boleta + 1
            vcod_trabajador = UCase(RS!Tip_Trabajador) & RS!cod_trabajador
            Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(RS!importe_1), 0, RS!importe_1))
            Total_egresos = Total_egresos + CDbl(IIf(IsNull(RS!importe_2), 0, RS!importe_2))
            Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(RS!importe_3), 0, RS!importe_3))
            
            
            RS.MoveNext
                        
            If RS.EOF Then
                Exit Do
            End If
            If UCase(vcod_trabajador) = UCase(RS!Tip_Trabajador) & UCase(RS!cod_trabajador) Then
                I = I + 1
            End If
        Loop
        
        Plin ""
        'Plin "TOTAL INGRESOS             " & Format(Total_Ingresos, "#,###.00") & "            TOTAL DESCUENTOS   " & Format(Total_egresos, "#,###.00") & "       TOTAL APORTACIONES   " & Format(Total_Aportes, "#,###.00") & "     NETO A PAGAR  " & Format(NetoaPagar, "#,###.00")
        Plin "TOTAL INGRESOS                " & Format(Total_Ingresos, "#,###.00") & "             TOTAL DESCUENTOS   " & Format(Total_egresos, "#,###.00") & "             TOTAL APORTACIONES  " & Format(Total_Aportes, "#,###.00")
        Plin Space(90) & "NETO A PAGAR   " & Format(NetoaPagar, "#,###.00")
        
        For Aux = ilin To (vNumFilas_Boleta - 4) '4
            Plin " "
        Next
        
        If vemp = "03" Then
        Plin "                                  -----------------------------                ----------------------------"
        Plin "                                         Firma Trabajador                             Firma Empleador"
        
        Else
        Plin "                                  -----------------------------                ----------------------------"
        Plin "                                         Firma Trabajador                             Firma Empleador"
        End If
        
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
                       
        oPrint.SendPrint "c:\BOLETA.txt"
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
        If RS.EOF Then
            Exit For
        End If
    Next
    
End If
End Sub
Sub data_boleta_Empleado()
Dim I As Long
Dim vTrabajador As String, sopcion2 As String
Dim NetoaPagar As Double
Dim RS As New ADODB.Recordset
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

Set RS = GetRecordset(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA '" & Sopcion & "','" & scod_fabrica & "','" & Stip_Planilla & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & stip_trabajador & "','" & scod_trabajador & "','','" & sopcion2 & "'")
RS.MoveFirst

If RS.RecordCount Then



        
    For I = 1 To RS.RecordCount
        Set oPrint = New clsPrintFile
        Close #1
        Open "c:\BOLETA.txt" For Output As #1
    
        ilin = 0
        Plin Chr(15) & " "
        
        If CStr(Trim(GridEX1.Value(GridEX1.Columns("Ano").Index))) & Trim(RS!semana) < "200744" Then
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
        Plin " AÑO " & Trim(RS!Ano) & " MES " & Trim(RS!Mes_Contable) & IIf(RS!cod_clase_planilla = "03", "  GRATIFICACION   ", "  PERIODO MENSUAL  ") & Trim(RS!Mes_Contable)
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin "CODIGO          APELLIDOS Y NOMBRES             DOC.IDEN     FECHA ING.     FECHA CESE     REM. MENSUAL       PUESTO      DIAS TRAB."
        Plin UCase(RS!Tip_Trabajador) & "-" & Trim(RS!cod_trabajador) & "  " & RPad(Trim(RS!trabajador), 30, " ") & "          " & RPad(Trim(RS!nro_docide), 8, " ") & "     " & Trim(RS!fec_ingreso) & "    " & RPad(IIf(IsNull(RS!fec_cese), "", Trim(RS!fec_cese)), 12, " ") & "    S/. " & RPad(Trim(RS!sueldo1), 6, " ") & " " & RPad(Trim(RS!Ocupacion), 25, " ") & "   " & IIf(Trim(RS!dias) = 0, "", Trim(RS!dias))
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin "CENTRO COSTO                PERIODO VACACIONAL            C.U.S.P.P.                   AFP                    SITUACION ESPECIAL "
        Plin RPad(Trim(RS!COSTO), 30, " ") & RPad(Trim(RS!Vaca), 50, " ") & "    " & Trim(RS!cod_cuspp) & "       " & Trim(RS!Descripcion) & "            " & RPad(Trim(RS!Categoria), 25, " ")
        Plin "___________________________________________________________________________________________________________________________________"
        Plin "    REMUNERACIONES                                     DESCUENTOS                   APORTACIONES EMPLEADOR"
        Plin "___________________________________________________________________________________________________________________________________"
            
        Total_Ingresos = 0
        Total_egresos = 0
        Total_Aportes = 0
        NetoaPagar = CDbl(RS!total_boleta)
        
        Do While (vcod_trabajador = "" Or vcod_trabajador = UCase(RS!Tip_Trabajador) & RS!cod_trabajador)
            'Plin RPad(Trim(IIf(IsNull(rs!descripcion_1), Space(20), rs!descripcion_1)), 21, Space(20)) & LPad(IIf(IsNull(rs!horas) Or Trim(rs!horas) = 0, Space(7), rs!horas), 7, Space(7)) & LPad(IIf(IsNull(rs!importe_1), "", rs!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_2), Space(18), rs!descripcion_2)), 18, Space(18)) & Space(2) & LPad(IIf(IsNull(rs!importe_2), "", rs!importe_2), 7, "") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_3), "", rs!descripcion_3)), 15, " ") & LPad(IIf(IsNull(rs!importe_3), "", rs!importe_3), 6, " ")
             Plin RPad(Trim(IIf(IsNull(RS!descripcion_1), "", RS!descripcion_1)), 20, " ") & LPad(IIf(IsNull(RS!horas) Or Trim(RS!horas) = 0, "", RS!horas), 7, " ") & LPad(IIf(IsNull(RS!importe_1), "", RS!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_2), "", RS!descripcion_2)), 18, " ") & Space(2) & LPad(IIf(IsNull(RS!importe_2), "", RS!importe_2), 6, " ") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_3), "", RS!descripcion_3)), 15, " ") & LPad(IIf(IsNull(RS!importe_3), "", RS!importe_3), 6, " ")
            
            
            ContaFilas_Boleta = ContaFilas_Boleta + 1
            vcod_trabajador = UCase(RS!Tip_Trabajador) & RS!cod_trabajador
            Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(RS!importe_1), 0, RS!importe_1))
            Total_egresos = Total_egresos + CDbl(IIf(IsNull(RS!importe_2), 0, RS!importe_2))
            Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(RS!importe_3), 0, RS!importe_3))
            
            
            RS.MoveNext
                        
            If RS.EOF Then
                Exit Do
            End If
            If vcod_trabajador = UCase(RS!Tip_Trabajador) & RS!cod_trabajador Then
                I = I + 1
            End If
        Loop
        
        Plin ""
        Plin "TOTAL INGRESOS               " & Total_Ingresos & "              TOTAL DESCUENTOS   " & Total_egresos & "        TOTAL APORTACIONES  " & Total_Aportes & "     NETO A PAGAR  " & NetoaPagar
        'Plin ""
        'Plin ""
        
        For Aux = ilin To (vNumFilas_Boleta - 4)
            Plin " "
        Next
        
        Plin "                                  -----------------------------                ----------------------------"
        Plin "                                         Firma Trabajador                             Firma Empleador"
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
                       
        oPrint.SendPrint "c:\BOLETA.txt"
        Set oPrint = Nothing
       
        'Open "c:\BOLETA.txt" For Output As #1
        'Plin " "
        'Close #1
    
        'Open "c:\BOLETA1.txt" For Output As #1
        'Plin " "
        'Close #1

        If RS.EOF Then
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

strSQL = "rh_genera_boleta_hialpesa '" & Sopcion & "','" & Stip_Planilla & "','" & scod_fabrica & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & stip_trabajador & "','" & scod_trabajador & "','" & Txt_Inicio & "','" & Txt_Fin & "','" & scod_trabajador & "','" & sopcion2 & "'"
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
    ErrorHandler Err, "Reporte"
End Sub

Sub data_boleta_hialpesa_Empleados()
Dim Cadena As String
Dim I As Long
Dim vTrabajador As String
Dim RS As New ADODB.Recordset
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


Set RS = GetRecordset(cCONNECT, "rh_genera_boleta_hialpesa '" & Sopcion & "','" & stip_trabajador & "','" & scod_fabrica & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & stip_trabajador & "','" & scod_trabajador & "','" & Txt_Inicio & "','" & Txt_Fin & "','','" & sopcion2 & "'")


        Set oPrint = New clsPrintFile
        Close #1
        Open "c:\BOLETA.txt" For Output As #1
        'Open "c:\BOLETA.txt" For Binary Access Write As #1
        'Plin Chr(27) + "@"
        Plin Chr(27) & "C" & Chr(51)
RS.MoveFirst

If RS.RecordCount Then
    For I = 1 To RS.RecordCount
        RegT = RS!REG
        ilin = 0
        Total_Ingresos = 0#
        Total_egresos = 0#
        Total_Aportes = 0#
        NetoaPagar = 0#
      
        Plin Chr(15) & " "
    
    If UCase(vTrabajador) <> UCase(Trim(RS!Codigo)) Then
            Cadena = " "
            Plin " "
            Plin Space(20) & RPad(Trim(RS!DCategoria), 35, " ") & Space(25) & MonthName(RS!Mes) & Space(15) & RTrim(RS!Ano)
            Plin " "
            Plin Space(3) & Trim(RS!Codigo) & Space(10) & RPad(Trim(RS!trabajador), 35, " ") & Space(8) & RS!fec_ingreso & Space(12) & RS!des_ocupacion
            'Plin " "
            Plin " "
            Plin " "
            Plin RPad(Trim(RS!autogenerado), 20, " ") & Space(3) & RPad(Trim(RS!cod_cuspp), 17, " ") & RPad(Trim(RS!Categoria), 11, " ") & Space(7) & AlExp(RS!sueldo_Mensual, 10) & Space(8) & AlExp(RS!Cod_Cuenta_Deposito, 15) & Space(3) & "CREDITO"
            Plin " "
            Plin " "
            Plin " "
            Plin Space(3) & RPad(Trim(RS!fec_cese), 10, " ") & Space(7) & RPad(Trim(RS!Desafp), 25, " ") & Space(14) & RTrim(RS!cod_Cencost) & Space(12) & IIf(IsNull(RS!Fec_Inicio_Vacaciones), " ", "DEL " & Format(RS!Fec_Inicio_Vacaciones, "dd/mm/yy") & "AL" & Format(RS!Fec_Fin_Vacaciones, "dd/mm/yy"))
            Plin " "
            Plin " "
            Plin " "
            Plin " "
            If RegT >= 22 Then
            
            Else
                Plin " "
            End If

   End If
        vcod_trabajador = UCase(Trim(RS!Codigo))
        
       Do While (vcod_trabajador = "" Or UCase(vcod_trabajador) = UCase(RS!Codigo))
                  
            ContaFilas_Boleta = ContaFilas_Boleta + 1
            
                
            If RegT >= 22 Then
            
            Else
                If RS!concepto = "301" Then
                    Plin " "
                End If
                If RS!concepto = "501" Then
                    Plin " "
                End If
            End If
            
            If Left(RS!concepto, 1) = "1" Then
                If RTrim(RS!concepto) = "101" Then
                    Plin Space(3) & RPad(Trim(RS!Des_Concepto), 38, " ") & Space(0) & RTrim(Str(RS!dias)) & " DIAS-" & LTrim(Str(RS!horas)) & Space(3) & AlExp(RS!Importe, 10)
                Else
                    Plin Space(3) & RPad(Trim(RS!Des_Concepto), 38, " ") & Space(0) & IIf(AlExp(RS!horas, 9) = 0, Space(9), AlExp(RS!horas, 9)) & Space(6) & AlExp(RS!Importe, 10)
                End If
                
                Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(RS!Importe), 0, RS!Importe))
            End If
            
           
            If Left(RS!concepto, 1) = "2" Or Left(RS!concepto, 1) = "3" Or Left(RS!concepto, 1) = "4" Then
                Plin Space(3) & RPad(Trim(RS!Des_Concepto), 40, " ") & Space(30) & AlExp(RS!Importe, 10)
                Total_egresos = Total_egresos + CDbl(IIf(IsNull(RS!Importe), 0, RS!Importe))
            End If
            If Left(RS!concepto, 1) = "5" Then
               Plin Space(3) & RPad(Trim(RS!Des_Concepto), 40, " ") & Space(47) & AlExp(RS!Importe, 10)
               Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(RS!Importe), 0, RS!Importe))
            End If
            
            vcod_trabajador = UCase(RS!Codigo)
            SLINEA1 = UCase(RS!Linea1)
            SLINEA2 = UCase(RS!Linea2)
            
             RS.MoveNext
                        
            If RS.EOF Then
                Exit Do
            End If
            If vcod_trabajador = UCase(RS!Codigo) Then
                I = I + 1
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
        
        
        If RS.EOF Then
            Exit For
        End If
    Next
    Close #1

    EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\boleta.txt-//-c:\boleta1.txt-//-windows-1252-//-ibm850-//-")

    oPrint.SendPrint "c:\BOLETA.txt"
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
Dim I As Long
Dim vConcepto As String
Dim RS As New ADODB.Recordset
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

Set RS = GetRecordset(cCONNECT, "Rh_Muestra_Totales_Centro_Costo '" & scod_fabrica & "','" & SANO & "','" & SMES & "','" & Stip_Planilla & "','','N','','" & vusu & "'")

Set oPrint = New clsPrintFile
Close #1
Open "c:\Resumen.txt" For Output As #1
'Plin Chr(27) & "C" & Chr(53)
Plin Chr(27) & "C" & Chr(52)

RS.MoveFirst

If RS.RecordCount Then

    'For i = 1 To rs.RecordCount
    Do While Not RS.EOF
    
        RegT = RS!Nro
        vConcepto = UCase(Trim(RS!COSTO))
        ilin = 0
        Total_Ingresos = 0#
        Total_egresos = 0#
        Total_Aportes = 0#
        NetoaPagar = 0#
        
        Plin Chr(15) & " "
        '''
            Plin " "
            If Trim(RS!COSTO) = "" Then
                Plin Space(15) & "*** TOTAL GENERAL *** " & Space(47) & MonthName(RS!Mes) & Space(15) & RTrim(RS!aÑo)
            Else
                Plin Space(10) & "*** TOTALES POR CENTRO DE COSTO *** " & Space(35) & MonthName(RS!Mes) & Space(15) & RTrim(RS!aÑo)
            End If
  
            Plin " "
            Plin Space(20) & RPad(Trim(RS!COSTO), 40, " ")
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
        Do While vConcepto = UCase(Trim(RS!COSTO))
                 
                sconcepto1 = UCase(Trim(RS!COSTO))
                ContaFilas_Resumen = ContaFilas_Resumen + 1
                RegT = RS!Nro
        
                If RTrim(RS!Tip_Concepto) = "2" Then
                    Plin " "
                End If
                If Left(RTrim(RS!concepto), 3) = "501" Then
                    Plin " "
                End If
            
            If Left(RS!Tip_Concepto, 1) = "1" Then
                If RTrim(RS!Tip_Concepto) = "1" Then
                    Plin Space(5) & AlExp(RS!concepto, 38) & Space(17) & AlExp(RS!Importe, 10)
                    Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(RS!Importe), 0, RS!Importe))
                End If
            End If
          
                If Left(RS!Tip_Concepto, 1) = "2" Or Left(RS!Tip_Concepto, 1) = "3" Or Left(RS!Tip_Concepto, 1) = "4" Then
                    Plin Space(5) & RPad(Trim(RS!concepto), 40, " ") & Space(32) & AlExp(RS!Importe, 10)
                    Total_egresos = Total_egresos + CDbl(IIf(IsNull(RS!Importe), 0, RS!Importe))
                End If
                If Left(RS!Tip_Concepto, 1) = "5" Then
                   Plin Space(5) & RPad(Trim(RS!concepto), 40, " ") & Space(51) & AlExp(RS!Importe, 10)
                   Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(RS!Importe), 0, RS!Importe))
                End If
            
          
             
                        
            If RS.EOF Then Exit Do
                        
            'If vConcepto = Trim(rs!Costo) Then
            '    i = i + 1
            'End If
            
            If ContaFilas_Resumen = "25" Then
            MsgBox Str(ilin) + vConcepto
               For Aux = ilin To (vNumFilas_Boleta - 2)
                    Plin " "
                    X = 1
               Next
                If X = 1 Then
                    Plin " "
                    Plin " "
                    Plin " "
                    Plin " "
                    Plin Chr(12)
                End If
                
                ContaFilas_Resumen = 0
                X = 0
                vNumFilas_Boleta = 47
                ilin = 0
                Aux = 0
                'Plin " " ''OJO
                'Plin " "
                 Plin Chr(15) & " "
            Plin " "
            If Trim(RS!COSTO) = "" Then
                Plin Space(15) & "*** TOTAL GENERAL *** " & Space(47) & MonthName(RS!Mes) & Space(15) & RTrim(RS!aÑo)
            Else
                Plin Space(10) & "*** TOTALES POR CENTRO DE COSTO *** " & Space(35) & MonthName(RS!Mes) & Space(15) & RTrim(RS!aÑo)
            End If
  
            Plin " "
            Plin Space(20) & RPad(Trim(RS!COSTO), 40, " ")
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
            RS.MoveNext
            If RS.EOF Then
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
                X = 1
                Next
            Else
                For Aux = ilin To (vNumFilas_Boleta)
                Plin " "
                X = 1
                Next
            End If
            If X = 1 Then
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
        
        If RS.EOF Then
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
Dim I As Long
Dim A As Long
Dim vTrabajador As String, sopcion2 As String
Dim NetoaPagar As Double
Dim RS As New ADODB.Recordset
Dim RSAUX As New ADODB.Recordset
'If GridEX1.Row = 0 Then Exit Sub
Dim Fecha As String
Fecha = Format(Date, " dd - mm - yyyy")

'12/12/2006
Dim m As String
m = Left(Right(Date, 7), 2)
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


Set RS = GetRecordset(cCONNECT, "RH_GENERA_MATRIZ_EMISION_BOLETA '" & Sopcion & "','" & scod_fabrica & "','" & Stip_Planilla & "','" & Snum_corre_planilla & "','" & Txt_Centro & "','" & stip_trabajador & "','" & scod_trabajador & "','','" & sopcion2 & "'")
RS.MoveFirst

If RS.RecordCount Then
        
        
      'Set RSAUX = GetRecordset(cCONNECT, "select * FROM   DBO.CN_DEVUELVE_SUBSIDIOS ( '" & Stip_planilla & "', '" & scod_fabrica & "' , '" & Snum_corre_planilla & "' ,'" & stip_trabajador & "'  , '" & sCod_trabajador & "')")
      'MsgBox (RSAUX.RecordCount)
        
    For I = 1 To RS.RecordCount
    
        Set RSAUX = GetRecordset(cCONNECT, "select * FROM   DBO.CN_DEVUELVE_SUBSIDIOS ( '" & Stip_Planilla & "', '" & scod_fabrica & "' , '" & Snum_corre_planilla & "' ,'" & stip_trabajador & "'  , '" & scod_trabajador & "')")
    
        Set oPrint = New clsPrintFile
        Close #1
        Open "c:\BOLETA.txt" For Output As #1
        ilin = 0
        Plin Chr(15) & " "
        Plin "                              CONSTANCIA DE PAGO DE SUBSIDIO ESSALUD ( D.S Nº 029-84-PCM)                                          "
        Plin "                                    SEMANA Nª " & RS!semana & "  del " & RS!Fec_Inicio & " al " & RS!Fec_Fin & "                   "
        'Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        'Plin "Lugar y Fecha:  Zarate, " & fecha & "   " & mes
        'Plin "Lugar y Fecha:  Zarate, " & dia & " de " & mes & " del  " & anio
        If CStr(Trim(GridEX1.Value(GridEX1.Columns("Ano").Index))) & Trim(RS!semana) < "200744" Then
        Plin "EMPLEADOR    :  COTTON BEL E.I.R.L.                                                                    REG.PATRONAL 20342738479#"
        Else
        Plin "EMPLEADOR    :  HILANDERIA DEL ALGODON PERUANO S.A.                                                    REG.PATRONAL 20418108151#"
        End If
        
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin " CODIGO                                         TRABAJADOR                    FECHA INGRESO            DOCUMENTO DE IDENTIDAD      "
        Plin " " & RPad(UCase(RS!Tip_Trabajador) & "-" & Trim(RS!cod_trabajador), 20, "") & " " & Space(32) & " " & RPad(Trim(RS!trabajador), 35, " ") & " " & Space(2) & " " & RPad(Trim(RS!fec_ingreso), 10, " ") & " " & Space(18) & " " & RPad(Trim(RS!nro_docide), 8, " ") & "  "
        'cadena = cadena & "--> " & UCase(rs!tip_trabajador) & "-" & Trim(rs!cod_trabajador)
        Plin "-----------------------------------------------------------------------------------------------------------------------------------"
        Plin " OCUPACION                                 AREA/SECCION/DEPARTAMENTO                                           CUSPP               "
        'Plin " " & Trim(rs!Ocupacion) & "                        " & RPad(Trim(rs!COSTO), 30, " ") & "                                      " & Trim(rs!cod_cuspp) & ""
        Plin " " & RPad(Trim(RS!Ocupacion), 20, "") & " " & Space(28) & " " & RPad(Trim(RS!COSTO), 30, " ") & " " & Space(29) & " " & Trim(RS!cod_cuspp) & ""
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
        NetoaPagar = CDbl(RS!total_boleta)
        
        Do While (vcod_trabajador = "" Or vcod_trabajador = UCase(RS!Tip_Trabajador) & RS!cod_trabajador)
            'Plin RPad(Trim(IIf(IsNull(rs!descripcion_1), Space(20), rs!descripcion_1)), 21, Space(20)) & LPad(IIf(IsNull(rs!horas) Or Trim(rs!horas) = 0, Space(7), rs!horas), 7, Space(7)) & LPad(IIf(IsNull(rs!importe_1), "", rs!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_2), Space(18), rs!descripcion_2)), 18, Space(18)) & Space(2) & LPad(IIf(IsNull(rs!importe_2), "", rs!importe_2), 7, "") & "             " & RPad(Trim(IIf(IsNull(rs!descripcion_3), "", rs!descripcion_3)), 15, " ") & LPad(IIf(IsNull(rs!importe_3), "", rs!importe_3), 6, " ")
             
             
            Plin RPad(Trim(IIf(IsNull(RS!descripcion_1), "", RS!descripcion_1)), 20, " ") & LPad(IIf(IsNull(RS!horas) Or Trim(RS!horas) = 0, "", RS!horas), 7, " ") & LPad(IIf(IsNull(RS!importe_1), "", RS!importe_1), 9, " ") & "             " & RPad(Trim(IIf(IsNull(RS!descripcion_2), "", RS!descripcion_2)), 18, " ") & Space(2) & LPad(IIf(IsNull(RS!importe_2), "", RS!importe_2), 6, " ")
            
            
            ContaFilas_Boleta = ContaFilas_Boleta + 1
            vcod_trabajador = UCase(RS!Tip_Trabajador) & RS!cod_trabajador
            Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(RS!importe_1), 0, RS!importe_1))
            Total_egresos = Total_egresos + CDbl(IIf(IsNull(RS!importe_2), 0, RS!importe_2))
            Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(RS!importe_3), 0, RS!importe_3))
            
            
            RS.MoveNext
                        
            If RS.EOF Then
                Exit Do
            End If
            If vcod_trabajador = UCase(RS!Tip_Trabajador) & RS!cod_trabajador Then
                I = I + 1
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
                       
        oPrint.SendPrint "c:\BOLETA.txt"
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
        If RS.EOF Then
            Exit For
        End If
    Next
    
   
End If
End Sub

Sub ObtenerMes(ByVal SMES As String)

Select Case SMES
Case "01"
Mes = "Enero"
Case "02"
Mes = "Febrero"
Case "03"
Mes = "Marzo"
Case "04"
Mes = "Abril"
Case "05"
Mes = "Mayo"
Case "06"
Mes = "Junio"
Case "07"
Mes = "Julio"
Case "08"
Mes = "Agosto"
Case "09"
Mes = "Septiembre"
Case "10"
Mes = "Octubre"
Case "11"
Mes = "Noviembre"
Case "12"
Mes = "Diciembre"


End Select
 
End Sub















Sub Planilla_Resumen_Obreros()
Dim oo As Object
On Error GoTo errDAta

strSQL = "rh_genera_boleta_hialpesa_Agrupado '" & Sopcion & "','" & Stip_Planilla & "','" & Txtcod_Fabrica & "','" & Snum_corre_planilla & "'"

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
    ErrorHandler Err, "Reporte"
End Sub

Sub ReporteSUBSI2()
Dim RS As New ADODB.Recordset
Dim oo As Object
On Error GoTo ErrorImpresion
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\rptDetalleSubsidioFormato2.XLT"
    
    Dim adoRs As ADODB.Recordset
    Set adoRs = CargarRecordSetDesconectado("EXEC RH_DETALLE_REMUNERACIONES_SUBSIDIOS '" & Snum_corre_planilla & "','" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "', '" & Mid(GridEX1.Value(GridEX1.Columns("codigo").Index), 1, 1) & "', '" & Mid(GridEX1.Value(GridEX1.Columns("codigo").Index), 3, 4) & "' ", cCONNECT)
    oo.Visible = True
    oo.Run "REPORTE", "", adoRs
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
   
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set RS = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub

Sub ReporteSUBSI()
Dim RS As New ADODB.Recordset
Dim oo As Object
Dim sEmpresa As String
On Error GoTo ErrorImpresion

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptDetalleSubsidio.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.Value(GridEX1.Columns("codigo").Index), GridEX1.Value(GridEX1.Columns("apellido_paterno").Index), GridEX1.Value(GridEX1.Columns("apellido_materno").Index), GridEX1.Value(GridEX1.Columns("nombre_trabajador").Index), GridEX1.Value(GridEX1.Columns("fec_ingreso").Index), GridEX1.Value(GridEX1.Columns("cod_cenCost").Index), GridEX1.Value(GridEX1.Columns("descripcion").Index), Stip_Planilla, Snum_corre_planilla, GridEX1.Value(GridEX1.Columns("cod_fabrica").Index), Mid(GridEX1.Value(GridEX1.Columns("codigo").Index), 1, 1), Mid(GridEX1.Value(GridEX1.Columns("codigo").Index), 3, 4), cCONNECT, sEmpresa
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set RS = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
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
Dim I As Integer
    If lstCods.ListCount <= 0 Then
        Aviso "Debe seleccionar " & Me.Opt_Lista_Codigo.Caption, 1
        Exit Sub
    End If
     
    Cods = ""
    For I = 0 To lstCods.ListCount - 1
        lstCods.ListIndex = I
        Cods = Cods & lstCods.Text
        If I <> lstCods.ListCount - 1 Then
            Cods = Cods & ","
        End If
    Next
End Sub

Private Sub lstCods_DblClick()
    lstCods.RemoveItem lstCods.ListIndex
End Sub
