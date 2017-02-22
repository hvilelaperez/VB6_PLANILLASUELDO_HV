VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmCalculoSubsidioDetalle 
   Caption         =   "Calculo de Subsidio Detalle"
   ClientHeight    =   5625
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12570
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   12570
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      Enabled         =   0   'False
      Height          =   945
      Left            =   120
      TabIndex        =   1
      Top             =   4560
      Width           =   9615
      Begin VB.TextBox TxtSubsidioDiario 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         Height          =   285
         Left            =   8350
         TabIndex        =   11
         Text            =   "0.00"
         Top             =   195
         Width           =   1095
      End
      Begin VB.TextBox TxtImpSubsidio 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   10250
            SubFormatType   =   1
         EndProperty
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   8350
         TabIndex        =   5
         Text            =   "0.00"
         Top             =   555
         Width           =   1095
      End
      Begin VB.TextBox TxtDiaSubsidiado 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         Height          =   285
         Left            =   2010
         TabIndex        =   4
         Text            =   "0"
         Top             =   555
         Width           =   1095
      End
      Begin VB.TextBox TxtMesComputado 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         Height          =   285
         Left            =   5280
         TabIndex        =   3
         Text            =   "0"
         Top             =   195
         Width           =   855
      End
      Begin VB.TextBox TxtRemuneracion 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         Height          =   285
         Left            =   2010
         TabIndex        =   2
         Text            =   "0.00"
         Top             =   195
         Width           =   1095
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Subsidio Diario :"
         Height          =   195
         Left            =   6600
         TabIndex        =   12
         Top             =   230
         Width           =   1140
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Total Subsidio :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   6600
         TabIndex        =   9
         Top             =   600
         Width           =   1350
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Dias Subsidiados :"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   600
         Width           =   1305
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Meses Computados :"
         Height          =   195
         Left            =   3570
         TabIndex        =   7
         Top             =   230
         Width           =   1485
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Total Remuneración :"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   230
         Width           =   1530
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4245
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12345
      _ExtentX        =   21775
      _ExtentY        =   7488
      Version         =   "2.0"
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      UseEvenOddColor =   -1  'True
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmCalculoSubsidioDetalle.frx":0000
      Column(2)       =   "FrmCalculoSubsidioDetalle.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmCalculoSubsidioDetalle.frx":016C
      FormatStyle(2)  =   "FrmCalculoSubsidioDetalle.frx":02A4
      FormatStyle(3)  =   "FrmCalculoSubsidioDetalle.frx":0354
      FormatStyle(4)  =   "FrmCalculoSubsidioDetalle.frx":0408
      FormatStyle(5)  =   "FrmCalculoSubsidioDetalle.frx":04E0
      FormatStyle(6)  =   "FrmCalculoSubsidioDetalle.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmCalculoSubsidioDetalle.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   720
      Left            =   10080
      TabIndex        =   10
      Top             =   4680
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   1270
      Custom          =   $"FrmCalculoSubsidioDetalle.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   690
      ControlSeparator=   40
   End
End
Attribute VB_Name = "FrmCalculoSubsidioDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Num_Registro As Integer
Public Tip_Planilla As String
Public Cod_Fabrica As String
Public Tip_Trabajador As String
Public Cod_Trabajador As String
Public Nom_Trabajador As String

Public Sub Mostrar()
    Dim strSQL As String
    On Error GoTo Fin

    strSQL = "EXEC RH_Consulta_Calculo_Subsidio_Trabajador_Detalle '" & Num_Registro & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

    TxtRemuneracion = Format(GridEX1.Value(GridEX1.Columns("TOT_REM").Index), "#,##0.00")
    TxtMesComputado = Format(GridEX1.Value(GridEX1.Columns("MES_COM").Index), "#,##0")
    TxtSubsidioDiario = Format(GridEX1.Value(GridEX1.Columns("SUB_DIA").Index), "#,##0.00")
    
    TxtDiaSubsidiado = Format(GridEX1.Value(GridEX1.Columns("DIA_SUB").Index), "#,##0")
    TxtImpSubsidio = Format(GridEX1.Value(GridEX1.Columns("IMP_SUB").Index), "#,##0.00")
    
    GridEX1.Columns("TOT_REM").Width = 0
    GridEX1.Columns("MES_COM").Width = 0
    GridEX1.Columns("SUB_DIA").Width = 0
    GridEX1.Columns("DIA_SUB").Width = 0
    GridEX1.Columns("IMP_SUB").Width = 0

    GridEX1.Columns("ANO").Width = 650
    GridEX1.Columns("ANO").Caption = "Año"
    GridEX1.Columns("ANO").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("ANO").TextAlignment = jgexAlignCenter
    
    GridEX1.Columns("MES").Width = 500
    GridEX1.Columns("MES").Caption = "Mes"
    GridEX1.Columns("MES").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("MES").TextAlignment = jgexAlignCenter

    GridEX1.Columns("REM").Width = 1100
    GridEX1.Columns("REM").Caption = "Rem.Basica"
    GridEX1.Columns("REM").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("REM").TextAlignment = jgexAlignRight
    GridEX1.Columns("REM").Format = "###,##0.00"

    GridEX1.Columns("FAM").Width = 1100
    GridEX1.Columns("FAM").Caption = "Asig.Fam."
    GridEX1.Columns("FAM").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("FAM").TextAlignment = jgexAlignRight
    GridEX1.Columns("FAM").Format = "###,##0.00"
    
    GridEX1.Columns("HEX").Width = 1100
    GridEX1.Columns("HEX").Caption = "Hora Ext."
    GridEX1.Columns("HEX").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("HEX").TextAlignment = jgexAlignRight
    GridEX1.Columns("HEX").Format = "###,##0.00"

    GridEX1.Columns("VAC").Width = 1100
    GridEX1.Columns("VAC").Caption = "Vacaciones"
    GridEX1.Columns("VAC").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("VAC").TextAlignment = jgexAlignRight
    GridEX1.Columns("VAC").Format = "###,##0.00"
    
    GridEX1.Columns("SUB").Width = 1100
    GridEX1.Columns("SUB").Caption = "Subsidio"
    GridEX1.Columns("SUB").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("SUB").TextAlignment = jgexAlignRight
    GridEX1.Columns("SUB").Format = "###,##0.00"
    
    GridEX1.Columns("REI").Width = 1100
    GridEX1.Columns("REI").Caption = "Reintegro"
    GridEX1.Columns("REI").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("REI").TextAlignment = jgexAlignRight
    GridEX1.Columns("REI").Format = "###,##0.00"

    GridEX1.Columns("BON").Width = 1100
    GridEX1.Columns("BON").Caption = "Bonificación"
    GridEX1.Columns("BON").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("BON").TextAlignment = jgexAlignRight
    GridEX1.Columns("BON").Format = "###,##0.00"
    
    GridEX1.Columns("FER").Width = 1100
    GridEX1.Columns("FER").Caption = "Feriado"
    GridEX1.Columns("FER").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("FER").TextAlignment = jgexAlignRight
    GridEX1.Columns("FER").Format = "###,##0.00"
    
    GridEX1.Columns("OTR").Width = 1100
    GridEX1.Columns("OTR").Caption = "Otros"
    GridEX1.Columns("OTR").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("OTR").TextAlignment = jgexAlignRight
    GridEX1.Columns("OTR").Format = "###,##0.00"
    
    GridEX1.Columns("TOT").Width = 1280
    GridEX1.Columns("TOT").Caption = "Total"
    GridEX1.Columns("TOT").HeaderAlignment = jgexAlignCenter
    GridEX1.Columns("TOT").TextAlignment = jgexAlignRight
    GridEX1.Columns("TOT").Format = "###,##0.00"

    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim strSQL  As String
    Select Case ActionName
    Case "IMPRIMIR"
        Call IMPRIMIR
    Case "SALIR"
        Unload Me
    End Select
End Sub
Sub IMPRIMIR()

Dim oo As Object
Dim men As String

On Error GoTo ErrorImpresion

   
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptListaSubsidioDetalle.xlt"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, Num_Registro, cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
