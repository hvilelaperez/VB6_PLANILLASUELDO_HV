VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_ShowVacaciones 
   Caption         =   "Programa Vacaciones"
   ClientHeight    =   5685
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12720
   LinkTopic       =   "Form1"
   ScaleHeight     =   5685
   ScaleWidth      =   12720
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   4170
      Left            =   11280
      TabIndex        =   7
      Top             =   1080
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   7355
      Custom          =   $"Frm_ShowVacaciones.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   600
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   12615
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   1320
         MaxLength       =   10
         TabIndex        =   1
         Top             =   600
         Width           =   1095
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   2400
         TabIndex        =   9
         Top             =   600
         Width           =   2895
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   11160
         TabIndex        =   5
         Top             =   240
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
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1320
         TabIndex        =   3
         Top             =   240
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   124190723
         CurrentDate     =   38671
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Centro Costo"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   600
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Periodo"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   540
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4695
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   11295
      Begin VB.Frame Fra_Planilla 
         Height          =   2535
         Left            =   3000
         TabIndex        =   23
         Top             =   1440
         Visible         =   0   'False
         Width           =   4335
         Begin VB.CommandButton CmdLimpiarPlan 
            Caption         =   "Limpiar"
            Height          =   255
            Left            =   3480
            TabIndex        =   28
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox CmbLocal 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   27
            Top             =   840
            Width           =   2175
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   1200
            TabIndex        =   26
            Top             =   360
            Width           =   495
         End
         Begin VB.TextBox Txt_Planilla 
            Height          =   285
            Left            =   1680
            TabIndex        =   25
            Top             =   360
            Width           =   1815
         End
         Begin MSComCtl2.DTPicker DTPicker3 
            Height          =   300
            Left            =   1200
            TabIndex        =   24
            Top             =   1320
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MMMM yyyy"
            Format          =   117440515
            CurrentDate     =   38671
         End
         Begin FunctionsButtons.FunctButt FunctButt4 
            Height          =   510
            Left            =   960
            TabIndex        =   29
            Top             =   1800
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_ShowVacaciones.frx":026F
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Local"
            Height          =   195
            Left            =   120
            TabIndex        =   32
            Top             =   840
            Width           =   390
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Mes"
            Height          =   195
            Left            =   120
            TabIndex        =   31
            Top             =   1440
            Width           =   300
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla"
            Height          =   195
            Left            =   120
            TabIndex        =   30
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.Frame Fra_Trabajador 
         BackColor       =   &H00C0FFFF&
         Height          =   2895
         Left            =   2880
         TabIndex        =   10
         Top             =   1440
         Visible         =   0   'False
         Width           =   4695
         Begin VB.CommandButton Command2 
            Caption         =   "&Cancelar"
            Height          =   495
            Left            =   2280
            TabIndex        =   22
            Top             =   2280
            Width           =   1215
         End
         Begin VB.CommandButton Command1 
            Caption         =   "&Grabar"
            Height          =   495
            Left            =   1080
            TabIndex        =   21
            Top             =   2280
            Width           =   1095
         End
         Begin MSComCtl2.DTPicker DTPicker2 
            Height          =   300
            Left            =   1800
            TabIndex        =   20
            Top             =   1800
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   117964801
            CurrentDate     =   38671
         End
         Begin VB.TextBox Txt_Nombres 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            TabIndex        =   18
            Top             =   1440
            Width           =   2775
         End
         Begin VB.TextBox Txt_Apellido_Materno 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            TabIndex        =   17
            Top             =   1080
            Width           =   2775
         End
         Begin VB.TextBox Txt_Apellido_Paterno 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            TabIndex        =   16
            Top             =   720
            Width           =   2775
         End
         Begin VB.TextBox Txt_Codigo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            TabIndex        =   12
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "Fecha"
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
            Left            =   240
            TabIndex        =   19
            Top             =   1800
            Width           =   540
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "Nombres"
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
            Left            =   240
            TabIndex        =   15
            Top             =   1440
            Width           =   750
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "Apellido Materno"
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
            Left            =   240
            TabIndex        =   14
            Top             =   1080
            Width           =   1440
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "Apellido Paterno"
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
            Left            =   240
            TabIndex        =   13
            Top             =   720
            Width           =   1410
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "Codigo"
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
            Left            =   240
            TabIndex        =   11
            Top             =   360
            Width           =   600
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4455
         Left            =   45
         TabIndex        =   6
         Top             =   120
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   7858
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_ShowVacaciones.frx":0308
         Column(2)       =   "Frm_ShowVacaciones.frx":03D0
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowVacaciones.frx":0474
         FormatStyle(2)  =   "Frm_ShowVacaciones.frx":05AC
         FormatStyle(3)  =   "Frm_ShowVacaciones.frx":065C
         FormatStyle(4)  =   "Frm_ShowVacaciones.frx":0710
         FormatStyle(5)  =   "Frm_ShowVacaciones.frx":07E8
         FormatStyle(6)  =   "Frm_ShowVacaciones.frx":08A0
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowVacaciones.frx":0980
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   600
      Top             =   6000
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_ShowVacaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public Tip_Trabajador As String
Public cod_trabajador As String
Public Cadena As String
Public cadena1 As String
Public SFECHA As String
Public oMenu As String

Private Sub CmdLimpiarPlan_Click()
CmbLocal.ListIndex = -1
End Sub

Private Sub Command1_Click()
Grabar
Fra_Trabajador.Visible = False
End Sub

Private Sub Command2_Click()
Fra_Trabajador.Visible = False
End Sub

Private Sub Form_Load()
Dim strSQL As String
DTPicker2.Value = Date
DTPicker1.Value = Date - 365
'strSQL = "exec vasist_hialpesa..AS_ListTable 'LOCA'"
'strSQL = VBsprintf(strSQL)
'Call LlenaCombo(CmbLocal, strSQL, cCONNECT)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "BUSCAR"
    mostrar

End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
'Case "IMPRIMIR"
    'If GridEX1.RowCount = 0 Then Exit Sub
    'Reporte
    
Case "STATUS"
    If GridEX1.RowCount = 0 Then Exit Sub
    Fra_Trabajador.Visible = True
    Txt_Apellido_Paterno = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
    Txt_Apellido_Materno = GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)
    Txt_nombres = GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
    Txt_Codigo = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index) + GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
    Tip_Trabajador = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
    cod_trabajador = GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index)
    DTPicker2 = GridEX1.Value(GridEX1.Columns("Fec_programada").Index)
    DTPicker2.SetFocus
Case "IMPRIMIR"
        Reporte_Vaca
Case "VACACIONES"
        Fra_Planilla.Visible = True
        Txt_Tipo = ""
        Txt_Planilla = ""
        Txt_Tipo.SetFocus
Case "ROLVACSIM"
    Reporte_Vaca_Sim
Case "ROLMENSUAL"
    Frm_SimulaMens.Show 1
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Reporte_Vaca
    Case "VACACIONES"
        Fra_Planilla.Visible = True
        Txt_Tipo = ""
        Txt_Planilla = ""
        Txt_Tipo.SetFocus
        
End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        cadena1 = "Rh_muestra_trabajadores_vacaciones_Programadas '" & Format(DTPicker1, "yyyy") & "','" & Txt_Tipo & "','" & Txt_Centro & "','" & Format(DTPicker3, "YYYY") & "','" & Format(DTPicker3, "mm") & "','" & Left(CmbLocal, 2) & "'"
        'Txt_Descosto.Text = cadena1
         Reporte_Fecha
        Fra_Planilla.Visible = False
    Case "CANCELAR"
        Txt_Tipo = ""
        Txt_Planilla = ""
        Fra_Planilla.Visible = False

End Select

End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
End If

End Sub
Public Sub BuscaCosto2(opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    
    strSQL = "Rh_Sm_Muestra_CentroCosto '" & opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Format(DTPicker1, "yyyy") & "','" & vusu & "'"
    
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

Public Sub BuscaCosto(Tipo As String)
On Error GoTo hand
 Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
    
                    oTipo.sQuery = "Rh_Sm_Muestra_CentroCosto '2','" & Txt_Centro & "','" & Txt_Descosto & "','" & Format(DTPicker1, "yyyy") & "','" & vusu & "'"
           
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Txt_Centro = Trim(Codigo)
                        Txt_Centro.Tag = Trim(cod_Cencost)
                        Txt_Descosto = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
                    FunctButt1.SetFocus
    
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub



Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
End If
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

   
strSQL = "rh_muestra_trabajadores_vacaciones_anual '3','" & Format(DTPicker1, "yyyy") & "','','','" & Txt_Centro & "','','" & vusu & "'"
Cadena = strSQL

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


GridEX1.Columns("Cod_Fabrica").Width = 0
'GridEX1.Columns("intIdLocal").Width = 0

GridEX1.FrozenColumns = 7

      
GridEX1.Columns("tip_trabajador").Width = 500
GridEX1.Columns("tip_trabajador").Caption = "Tipo"
GridEX1.Columns("tip_trabajador").HeaderAlignment = jgexAlignCenter
    
GridEX1.Columns("Cod_trabajador").Width = 800
GridEX1.Columns("Cod_trabajador").Caption = "Codigo"
GridEX1.Columns("Cod_trabajador").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("STATUS").Width = 1050
GridEX1.Columns("STATUS").Caption = "Codigo"
GridEX1.Columns("STATUS").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Fec_Minima").Width = 1000
GridEX1.Columns("Fec_Minima").Caption = "FecMinima"
GridEX1.Columns("Fec_Minima").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Fec_Maxima").Width = 1000
GridEX1.Columns("Fec_Maxima").Caption = "FecMaxima"
GridEX1.Columns("Fec_Maxima").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Fec_Programada").Width = 1100
GridEX1.Columns("Fec_Programada").Caption = "FecProgramada"
GridEX1.Columns("Fec_Programada").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Fecha_Reprogramacion").Width = 1100
GridEX1.Columns("Fecha_Reprogramacion").Caption = "Fec_Reprogra"
GridEX1.Columns("Fecha_Reprogramacion").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Dias_Efectivos_Trabajados").Width = 0
GridEX1.Columns("Feriados_Total").Width = 0
GridEX1.Columns("Feriados").Width = 0
'GridEX1.Columns("intIdCargo").Width = 0
GridEX1.Columns("Planta").Width = 0
GridEX1.Columns("Cargo").Width = 0






    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Grabar()
Dim sql As String
On Error GoTo hand

 sql = "Rh_Up_Fecha_Programada_Vacaciones '001','" & Tip_Trabajador & "','" & cod_trabajador & "','" & Format(DTPicker1, "yyyy") & "','" & DTPicker2 & "'"
 
 Call ExecuteSQL(cCONNECT, sql)
 
 mostrar
 
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Conceptos"
End Sub



Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
   
    oo.Workbooks.Open vRuta & "\Rpt_ProgVaca.xlt"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", Cadena, Format(DTPicker1, "yyyy"), cCONNECT
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub Reporte_Vaca_Sim()
On Error GoTo ErrorImpresion
Dim oo As Object

    SFECHA = Format(DTPicker1, "yyyy") + 1

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_Matrix_Vacacional.XLT"
    cadena1 = "Rh_Matriz_Vacacional_simulada '" & SFECHA & "','" & Txt_Centro & "'"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", cadena1, SFECHA, cCONNECT

    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub Reporte_Vaca()
On Error GoTo ErrorImpresion
Dim oo As Object

SFECHA = Format(DTPicker1, "yyyy")

    Set oo = CreateObject("excel.application")
    If Txt_Centro = "" Then
       oo.Workbooks.Open vRuta & "\Rpt_Matrix_Vacacional.XLT"
    Else
       oo.Workbooks.Open vRuta & "\Rpt_Matrix_Vacacional_Costo.XLT"
    End If
    
    cadena1 = "Rh_Matriz_Vacacional '" & SFECHA & "','" & Txt_Centro & "'"
    
    
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", cadena1, SFECHA, cCONNECT
    
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub


Sub Reporte_Fecha()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_Vacaciones_Fecha_Programadas.XLT"

    oo.Visible = True
    
    oo.DisplayAlerts = False
    oo.Run "REPORTE", cadena1, Format(DTPicker1, "yyyy"), Txt_Tipo, cCONNECT
    
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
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
        
    End If
    CmbLocal.SetFocus

End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
Dim strSQL As String
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
                    FunctButt4.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

