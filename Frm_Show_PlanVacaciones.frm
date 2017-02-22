VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Show_PlanVacaciones 
   Caption         =   "Plan Vacaciones Anual"
   ClientHeight    =   7260
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   12435
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   12435
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   1110
      Left            =   11205
      TabIndex        =   24
      Top             =   1320
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1958
      Custom          =   $"Frm_Show_PlanVacaciones.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   555
      Left            =   0
      TabIndex        =   8
      Top             =   6720
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   979
      Custom          =   $"Frm_Show_PlanVacaciones.frx":00A6
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   530
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   1215
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12375
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1080
         TabIndex        =   10
         Top             =   360
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   124452867
         CurrentDate     =   38671
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   11040
         TabIndex        =   7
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
      Begin VB.OptionButton Option4 
         Caption         =   "Todos"
         Height          =   255
         Left            =   3240
         TabIndex        =   6
         Top             =   840
         Width           =   1215
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Status"
         Height          =   255
         Left            =   3240
         TabIndex        =   5
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   3240
         TabIndex        =   4
         Top             =   360
         Width           =   1575
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   3240
         TabIndex        =   3
         Top             =   120
         Width           =   1695
      End
      Begin VB.Frame Fra_Costo 
         Height          =   975
         Left            =   5040
         TabIndex        =   12
         Top             =   120
         Width           =   5775
         Begin VB.TextBox Txt_Descosto 
            Height          =   285
            Left            =   1320
            TabIndex        =   14
            Top             =   240
            Width           =   2895
         End
         Begin VB.TextBox Txt_Centro 
            Height          =   285
            Left            =   240
            MaxLength       =   6
            TabIndex        =   13
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Fra_TipoTrabajador 
         Height          =   975
         Left            =   5040
         TabIndex        =   11
         Top             =   110
         Width           =   5775
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   960
            MaxLength       =   1
            TabIndex        =   19
            Text            =   "E"
            Top             =   555
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1440
            MaxLength       =   4
            TabIndex        =   21
            Top             =   555
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2280
            TabIndex        =   23
            Top             =   555
            Width           =   3105
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   960
            MaxLength       =   3
            TabIndex        =   18
            Text            =   "001"
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1680
            TabIndex        =   17
            Text            =   "Textil Only Star"
            Top             =   240
            Width           =   3705
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   120
            TabIndex        =   22
            Top             =   540
            Width           =   810
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   120
            TabIndex        =   20
            Top             =   225
            Width           =   570
         End
      End
      Begin VB.Frame Fra_status 
         Height          =   975
         Left            =   5040
         TabIndex        =   15
         Top             =   120
         Width           =   3615
         Begin VB.ComboBox Cbo_Status 
            Height          =   315
            Left            =   120
            TabIndex        =   16
            Top             =   480
            Width           =   2775
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Periodo"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   360
         Width           =   540
      End
   End
   Begin VB.Frame Frame1 
      Height          =   5535
      Left            =   0
      TabIndex        =   0
      Top             =   1200
      Width           =   11175
      Begin VB.Frame Fra_Fecha 
         Caption         =   "Relacion de Trabajadores Fecha Ingreso"
         Height          =   2655
         Left            =   3720
         TabIndex        =   25
         Top             =   2040
         Visible         =   0   'False
         Width           =   3975
         Begin VB.CommandButton Command1 
            Caption         =   "&Imprimir"
            Height          =   495
            Left            =   600
            TabIndex        =   29
            Top             =   1920
            Width           =   1215
         End
         Begin VB.CommandButton Command2 
            Caption         =   "&Cancelar"
            Height          =   495
            Left            =   2040
            TabIndex        =   28
            Top             =   1920
            Width           =   1215
         End
         Begin VB.TextBox Txt_TipoP 
            Height          =   285
            Left            =   1320
            TabIndex        =   27
            Top             =   480
            Width           =   495
         End
         Begin VB.TextBox Txt_Planillap 
            Height          =   285
            Left            =   1800
            TabIndex        =   26
            Top             =   480
            Width           =   1815
         End
         Begin MSComCtl2.DTPicker DTPicker4 
            Height          =   300
            Left            =   1320
            TabIndex        =   30
            Top             =   1440
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   124518401
            CurrentDate     =   38684
         End
         Begin MSComCtl2.DTPicker DTPicker3 
            Height          =   300
            Left            =   1320
            TabIndex        =   31
            Top             =   960
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   124518401
            CurrentDate     =   38684
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Inicio"
            Height          =   195
            Left            =   240
            TabIndex        =   34
            Top             =   960
            Width           =   870
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Fin"
            Height          =   195
            Left            =   240
            TabIndex        =   33
            Top             =   1440
            Width           =   705
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla"
            Height          =   195
            Left            =   240
            TabIndex        =   32
            Top             =   480
            Width           =   855
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   5175
         Left            =   45
         TabIndex        =   9
         Top             =   240
         Width           =   11055
         _ExtentX        =   19500
         _ExtentY        =   9128
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Show_PlanVacaciones.frx":02AB
         Column(2)       =   "Frm_Show_PlanVacaciones.frx":0373
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Show_PlanVacaciones.frx":0417
         FormatStyle(2)  =   "Frm_Show_PlanVacaciones.frx":054F
         FormatStyle(3)  =   "Frm_Show_PlanVacaciones.frx":05FF
         FormatStyle(4)  =   "Frm_Show_PlanVacaciones.frx":06B3
         FormatStyle(5)  =   "Frm_Show_PlanVacaciones.frx":078B
         FormatStyle(6)  =   "Frm_Show_PlanVacaciones.frx":0843
         ImageCount      =   0
         PrinterProperties=   "Frm_Show_PlanVacaciones.frx":0923
      End
      Begin VB.Frame Fra_Planilla 
         Height          =   2535
         Left            =   3600
         TabIndex        =   35
         Top             =   2040
         Visible         =   0   'False
         Width           =   4335
         Begin VB.TextBox Txt_Planilla 
            Height          =   285
            Left            =   1680
            TabIndex        =   40
            Top             =   360
            Width           =   1815
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   1200
            TabIndex        =   39
            Top             =   360
            Width           =   495
         End
         Begin VB.ComboBox CmbLocal 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   37
            Top             =   840
            Width           =   2175
         End
         Begin VB.CommandButton CmdLimpiarPlan 
            Caption         =   "Limpiar"
            Height          =   255
            Left            =   3480
            TabIndex        =   36
            Top             =   840
            Width           =   735
         End
         Begin FunctionsButtons.FunctButt FunctButt4 
            Height          =   510
            Left            =   960
            TabIndex        =   38
            Top             =   1800
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Show_PlanVacaciones.frx":0AFB
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin MSComCtl2.DTPicker DTPicker2 
            Height          =   300
            Left            =   1200
            TabIndex        =   41
            Top             =   1320
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MMMM"
            Format          =   124518403
            CurrentDate     =   38671
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla"
            Height          =   195
            Left            =   120
            TabIndex        =   44
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Mes"
            Height          =   195
            Left            =   120
            TabIndex        =   43
            Top             =   1440
            Width           =   300
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Local"
            Height          =   195
            Left            =   120
            TabIndex        =   42
            Top             =   840
            Width           =   390
         End
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   720
      Top             =   6480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Show_PlanVacaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public Sopcion As String
Public Cadena As String
Public cadena1 As String

Private Sub CmdLimpiarPlan_Click()
CmbLocal.ListIndex = -1
End Sub

Private Sub Command1_Click()
If Txt_TipoP = "" Then
MsgBox "Seleccionar el tipo de de trabajador ", vbCritical, "Vacaciones"
Txt_TipoP.SetFocus
Exit Sub

End If
'TxtTip_Trabajador = Txt_TipoP
cadena1 = "Rh_muestra_trabajadores_Segun_Fecha '" & Txt_TipoP & "','" & DTPicker3 & "','" & DTPicker4 & "'"
Reporte_Fecha
Fra_Fecha.Visible = False

End Sub

Private Sub Command2_Click()
 Txt_TipoP = ""
 Txt_Planillap = ""
 Fra_Fecha.Visible = False
End Sub

'Public Sopcion As String
Private Sub Form_Load()
Dim strSQL As String
Sopcion = "1"
Fillstatus
DTPicker1 = Now - 365
DTPicker3 = Now
DTPicker4 = Now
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

    Case "GENERAR"
          Grabar
    Case "DETALLE"
        If GridEX1.RowCount = 0 Then Exit Sub
        Frm_Detalle_DiasCompe.STxt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
        Frm_Detalle_DiasCompe.STxt_Materno = RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index))
        Frm_Detalle_DiasCompe.STxt_Nombre = RTrim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
        Frm_Detalle_DiasCompe.Scod_Trabajador = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
        Frm_Detalle_DiasCompe.Stip_Trabajador = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
        Frm_Detalle_DiasCompe.Stip_Trabajador = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
        Frm_Detalle_DiasCompe.Scod_Trabajador = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
        Frm_Detalle_DiasCompe.Caption = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)
        Frm_Detalle_DiasCompe.Ano = Format(DTPicker1, "yyyy")
        Frm_Detalle_DiasCompe.mostrar
        Frm_Detalle_DiasCompe.Show 1
    Case "TRABAJADOS"
        If GridEX1.RowCount = 0 Then Exit Sub
        Frm_Show_DiasTrabajados.Stip_Trabajador = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
        Frm_Show_DiasTrabajados.Scod_Trabajador = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
        Frm_Show_DiasTrabajados.Ano = Format(DTPicker1, "yyyy")
        Frm_Show_DiasTrabajados.mostrar 1
        Frm_Show_DiasTrabajados.Show 1
    Case "AJUSTADOS"
        If GridEX1.RowCount = 0 Then Exit Sub
        'Txt_Codigo = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index) + GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
        Frm_Detalle_DiasAjuste.Caption = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) + " " + GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) + " " + GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index)

        Frm_Detalle_DiasAjuste.STxt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
        Frm_Detalle_DiasAjuste.STxt_Materno = RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index))
        Frm_Detalle_DiasAjuste.STxt_Nombre = RTrim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
        Frm_Detalle_DiasAjuste.Scod_Trabajador = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
        Frm_Detalle_DiasAjuste.Stip_Trabajador = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
        Frm_Detalle_DiasAjuste.mostrar
        Frm_Detalle_DiasAjuste.Show 1
        mostrar

    'Case "IMPRIMIR"
        'If GridEX1.RowCount = 0 Then Exit Sub
'         Reporte
    Case "PROGRAMA"
         Reporte_Vaca
    'Case "SALIR"
     '   Unload Me
     Case "SUBSIDIO"
        If GridEX1.RowCount = 0 Then Exit Sub
            Frm_Show_DiasTrabajados.Stip_Trabajador = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
            Frm_Show_DiasTrabajados.Scod_Trabajador = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
            Frm_Show_DiasTrabajados.Ano = Format(DTPicker1, "yyyy")
            Frm_Show_DiasTrabajados.Caption = "Detalle Subsidios"
            Frm_Show_DiasTrabajados.mostrar 2
            Frm_Show_DiasTrabajados.Show 1
        
    
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "PERIODOS"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_ShowPeriodos_Vaca.Stip_Trabajador = GridEX1.Value(GridEX1.Columns("tip_trabajador").Index)
    Frm_ShowPeriodos_Vaca.Scod_Trabajador = GridEX1.Value(GridEX1.Columns("cod_trabajador").Index)
    Frm_ShowPeriodos_Vaca.mostrar
    Frm_ShowPeriodos_Vaca.Show 1
Case "VACACIONES"
    Fra_Planilla.Visible = True
    Sopcion = "1"
    Txt_Tipo = ""
    Txt_Planilla = ""
    Txt_Tipo.SetFocus
Case "RECORD"
    Fra_Planilla.Visible = True
    Sopcion = "2"
    Txt_Tipo = ""
    Txt_Planilla = ""
    Txt_Tipo.SetFocus
Case "INGRESADO"
    Fra_Fecha.Visible = True
    Sopcion = "3"
    Txt_TipoP = ""
    Txt_Planillap = ""
    Txt_TipoP.SetFocus
Case "IMPRIMIR"
        If GridEX1.RowCount = 0 Then Exit Sub
         Reporte
Case "SALIR"
        Unload Me

End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName


Case "IMPRIMIR"
    TxtTip_Trabajador = Txt_Tipo
    cadena1 = "rh_muestra_trabajadores_vacaciones_anual '5','" & Format(DTPicker1, "yyyy") & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & Txt_Centro & "','" & Left(Cbo_Status, 2) & "','','N','" & Format(DTPicker2, "MM") & "','" & Left(CmbLocal, 1) & "'"
    Reporte_Fecha
    Fra_Planilla.Visible = False
Case "CANCELAR"
    Txt_Tipo = ""
    Txt_Planilla = ""
    Fra_Planilla.Visible = False


End Select
End Sub

Private Sub Option1_Click()
    Txt_Descosto = ""
    Txt_Centro = ""
    TxtCod_Trabajador = ""
    TxtTip_Trabajador = ""
    Fra_Costo.Visible = False
    Fra_status.Visible = False
    Fra_TipoTrabajador.Visible = True
    TxtTip_Trabajador.SetFocus
End Sub

Private Sub Option2_Click()
    Sopcion = "3"
    Fra_Costo.Visible = True
    Fra_status.Visible = False
    Fra_TipoTrabajador.Visible = False
    Txt_Descosto = ""
    Txt_Centro = ""
    TxtCod_Trabajador = ""
    TxtTip_Trabajador = ""
    Txt_Centro.SetFocus
    
    
End Sub

Private Sub Option3_Click()
    Sopcion = "4"
    Txt_Descosto = ""
    Txt_Centro = ""
    TxtCod_Trabajador = ""
    TxtTip_Trabajador = ""
    Fra_Costo.Visible = False
    Fra_status.Visible = True
    Fra_TipoTrabajador.Visible = False
End Sub

Private Sub Option4_Click()
    Sopcion = "5"
    Txt_Descosto = ""
    Txt_Centro = ""
    TxtCod_Trabajador = ""
    TxtTip_Trabajador = ""
    Fra_Costo.Visible = False
    Fra_status.Visible = False
    Fra_TipoTrabajador.Visible = False


End Sub
Private Sub Fillstatus()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Flg_Status_Vacaciones,Descripcion from Rh_Status_Vacaciones"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Status.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Status.AddItem !Flg_Status_Vacaciones & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Status.ListCount > 0 Then Cbo_Status.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    FunctButt1.SetFocus
End If
End Sub

Sub Grabar()
Dim sql As String
On Error GoTo hand

 sql = "Rh_Genera_Archivo_Vacaciones_Anual '" & Format(DTPicker1, "yyyy") & "'"

 Call ExecuteSQL(cCONNECT, sql)
 
 MsgBox "Se Genero Con Exito ", vbDefault, "Vacaciones"
 
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Conceptos"
End Sub



Public Sub BuscaCosto(opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Sm_Muestra_CentroCosto '" & opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Format(DTPicker1, "yyyy") & "',''"
    
    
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



Private Sub Txt_Codigo_Change()

End Sub

Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)

End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
End If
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

Private Sub Txt_Planillap_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Planillap.Text) = "" Then
            Call Me.BUSCA_TIPO(3)
        Else
            Call Me.BUSCA_TIPO(1)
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
    DTPicker2.SetFocus
End Sub

Private Sub Txt_TipoP_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_TipoP.Text) = "" Then
            Call Me.BUSCA_TIPO(3)
            
        Else
            Call Me.BUSCA_TIPO(1)
        End If
        
    End If
    DTPicker3.SetFocus
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
End If

End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
End If

End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    'Call BUSCATRABAJADOR(1)
    TxtTip_Trabajador = UCase(TxtTip_Trabajador)
    TxtCod_Trabajador.SetFocus
End If

End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim RS As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%'"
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


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

If Sopcion = "1" Then
    If TxtCod_Trabajador <> "" Then
        Sopcion = "2"
    Else
        Sopcion = "1"
    End If
End If

If Sopcion = "3" And Txt_Centro = "" Then
        GridEX1.ClearFields
        MsgBox "Ingresar El Centro De Costo", vbCritical, "Sistema De Vacaciones"
        Exit Sub
End If



   
strSQL = "rh_muestra_trabajadores_vacaciones_anual '" & Sopcion & "','" & Format(DTPicker1, "yyyy") & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & Txt_Centro & "','" & Left(Cbo_Status, 2) & "','" & ComputerName & "'"
Cadena = strSQL


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.FrozenColumns = 6


GridEX1.Columns("Cod_Fabrica").Width = 0
GridEX1.Columns("Cod_Cencost").Width = 0
'GridEX1.Columns("intIdLocal").Width = 0
'GridEX1.Columns("intIdCargo").Width = 0

      
GridEX1.Columns("tip_trabajador").Width = 400
GridEX1.Columns("tip_trabajador").Caption = "Tipo"
GridEX1.Columns("tip_trabajador").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Cod_trabajador").Width = 800
GridEX1.Columns("Cod_trabajador").Caption = "Codigo"
GridEX1.Columns("Cod_trabajador").HeaderAlignment = jgexAlignCenter
    
GridEX1.Columns("Dias_Efectivos_Trabajados").Width = 1000
GridEX1.Columns("Dias_Efectivos_Trabajados").Caption = "Dias Trab"
GridEX1.Columns("Dias_Efectivos_Trabajados").HeaderAlignment = jgexAlignCenter

    
GridEX1.Columns("Dias_Subsidios").Width = 1000
GridEX1.Columns("Dias_Subsidios").Caption = "Dias Subsidios"
GridEX1.Columns("Dias_Subsidios").HeaderAlignment = jgexAlignCenter
    
    
GridEX1.Columns("Feriados_Total").Width = 1000
GridEX1.Columns("Feriados_Total").Caption = "TotalFeriados"
GridEX1.Columns("Feriados_Total").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Feriados").Width = 1000
GridEX1.Columns("Feriados").Caption = "Feriados"
GridEX1.Columns("Feriados").HeaderAlignment = jgexAlignCenter
    
    

    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
   
    oo.Workbooks.Open App.Path & "\Rpt_Vacaciones.XLT"
       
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

Sub Reporte_Vaca()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
   
    oo.Workbooks.Open App.Path & "\Rpt_Matrix_Vacacional.XLT"
    
    cadena1 = "Rh_Matriz_Vacacional '" & Format(DTPicker1, "yyyy") & "'"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", cadena1, Format(DTPicker1, "yyyy"), cCONNECT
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
    If Sopcion = "1" Then
        oo.Workbooks.Open App.Path & "\Rpt_Vacaciones_Fecha.XLT"
    End If
    If Sopcion = "2" Then
        oo.Workbooks.Open App.Path & "\Rpt_Vacaciones_Fecha_Dias.XLT"
    End If
        
    If Sopcion = "3" Then
        oo.Workbooks.Open App.Path & "\Rpt_Personal_Ingresado.XLT"
    End If

    oo.Visible = True
    
    oo.DisplayAlerts = False
    If Sopcion = "3" Then
    oo.Run "REPORTE", cadena1, Format(DTPicker1, "yyyy"), Txt_TipoP, DTPicker3, DTPicker4, cCONNECT
    Else
    oo.Run "REPORTE", cadena1, Format(DTPicker1, "yyyy"), Txt_Tipo, cCONNECT
    End If
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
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
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla  group by Tip_Planilla,Descripción ORDER BY Descripción"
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

Public Sub BUSCA_TIPO(Tipo As Integer)
Dim strSQL As String
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_TipoP.Text) & "'"
                    Me.Txt_Planillap.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planillap.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_TipoP = Trim(Codigo)
                        Me.Txt_Planillap = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

