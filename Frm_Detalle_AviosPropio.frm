VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Detalle_AviosPropio 
   Caption         =   "Detalle Cuotas Prestamo"
   ClientHeight    =   6315
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9255
   LinkTopic       =   "Form1"
   ScaleHeight     =   6315
   ScaleWidth      =   9255
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   120
      TabIndex        =   3
      Top             =   0
      Width           =   9015
      Begin VB.TextBox Txt_Monto 
         Alignment       =   1  'Right Justify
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
         Height          =   300
         Left            =   1680
         TabIndex        =   5
         Text            =   "0"
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox Txt_Monto1 
         Alignment       =   1  'Right Justify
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
         Height          =   300
         Left            =   4080
         TabIndex        =   4
         Text            =   "0"
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Monto Prestamo"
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
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   1380
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Monto Cuotas"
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
         Height          =   195
         Left            =   2760
         TabIndex        =   6
         Top             =   240
         Width           =   1185
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   2
      Top             =   5760
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"Frm_Detalle_AviosPropio.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4575
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   9135
      Begin GridEX20.GridEX GridEX1 
         Height          =   4335
         Left            =   75
         TabIndex        =   1
         Top             =   120
         Width           =   9015
         _ExtentX        =   15901
         _ExtentY        =   7646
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
         Column(1)       =   "Frm_Detalle_AviosPropio.frx":00D5
         Column(2)       =   "Frm_Detalle_AviosPropio.frx":019D
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_AviosPropio.frx":0241
         FormatStyle(2)  =   "Frm_Detalle_AviosPropio.frx":0379
         FormatStyle(3)  =   "Frm_Detalle_AviosPropio.frx":0429
         FormatStyle(4)  =   "Frm_Detalle_AviosPropio.frx":04DD
         FormatStyle(5)  =   "Frm_Detalle_AviosPropio.frx":05B5
         FormatStyle(6)  =   "Frm_Detalle_AviosPropio.frx":066D
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_AviosPropio.frx":074D
      End
   End
End
Attribute VB_Name = "Frm_Detalle_AviosPropio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public stipo_trabajador As String
Public scod_trabajador  As String
Public ssec             As String
Public Snombres         As String
Public scod_fabrica  As String

Private Sub Form_Load()
Dim sSeguridad As String
   
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad


End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Frm_Ingreso_Cuotas.Txt_Codigo = stipo_trabajador + scod_trabajador
    Frm_Ingreso_Cuotas.Txt_Apellidos_Nombres = Snombres
    Frm_Ingreso_Cuotas.stipo_trabajador = stipo_trabajador
    Frm_Ingreso_Cuotas.scod_trabajador = scod_trabajador
    Frm_Ingreso_Cuotas.scod_fabrica = scod_fabrica
    Frm_Ingreso_Cuotas.ssec = ssec
    Frm_Ingreso_Cuotas.sAccion = "I"
    Frm_Ingreso_Cuotas.Txt_Cuota = 0
    Frm_Ingreso_Cuotas.Txt_Cuota.Enabled = False
    Frm_Ingreso_Cuotas.Txt_Sec = ssec
        If GridEX1.Value(GridEX1.Columns("COD_TIPO_PERIODO").Index) = "S" Then
        
        Frm_Ingreso_Cuotas.fra_ano.Visible = False
        Frm_Ingreso_Cuotas.fraSemana.Visible = True
    End If
    
    If GridEX1.Value(GridEX1.Columns("COD_TIPO_PERIODO").Index) = "M" Then
        Frm_Ingreso_Cuotas.fra_ano.Visible = True
        Frm_Ingreso_Cuotas.fraSemana.Visible = False
    End If
    
    If scod_fabrica = "001" And stipo_trabajador = "O" Then
        Frm_Ingreso_Cuotas.fra_ano.Visible = False
        Frm_Ingreso_Cuotas.fraSemana.Visible = True
    Else
        Frm_Ingreso_Cuotas.fra_ano.Visible = True
        Frm_Ingreso_Cuotas.fraSemana.Visible = False
    End If

    Frm_Ingreso_Cuotas.Show 1
    
    mostrar
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Ingreso_Cuotas.Txt_Codigo = stipo_trabajador + scod_trabajador
    Frm_Ingreso_Cuotas.Txt_Apellidos_Nombres = Snombres
    Frm_Ingreso_Cuotas.stipo_trabajador = stipo_trabajador
    Frm_Ingreso_Cuotas.scod_trabajador = scod_trabajador
    Frm_Ingreso_Cuotas.scod_fabrica = scod_fabrica
    Frm_Ingreso_Cuotas.ssec = ssec
    Frm_Ingreso_Cuotas.Txt_Sec = ssec
    Frm_Ingreso_Cuotas.sAccion = "U"
    Frm_Ingreso_Cuotas.Txt_Cuota.Enabled = False
    Frm_Ingreso_Cuotas.Txt_Cuota = GridEX1.Value(GridEX1.Columns("Cuota").Index)
    Frm_Ingreso_Cuotas.Txt_Monto = GridEX1.Value(GridEX1.Columns("Monto").Index)
    Frm_Ingreso_Cuotas.Txt_Observaciones = GridEX1.Value(GridEX1.Columns("Observaciones").Index)
    
    
    
    If GridEX1.Value(GridEX1.Columns("COD_TIPO_PERIODO").Index) = "S" Then
        Frm_Ingreso_Cuotas.txtAnhioSem = GridEX1.Value(GridEX1.Columns("Ano").Index)
        Frm_Ingreso_Cuotas.txtSemana = GridEX1.Value(GridEX1.Columns("Mes").Index)
        Frm_Ingreso_Cuotas.fra_ano.Visible = False
        Frm_Ingreso_Cuotas.fraSemana.Visible = True
    End If
    
    If GridEX1.Value(GridEX1.Columns("COD_TIPO_PERIODO").Index) = "M" Then
        Frm_Ingreso_Cuotas.DTPicker1 = "01" + "/" + GridEX1.Value(GridEX1.Columns("Mes").Index) + "/" + GridEX1.Value(GridEX1.Columns("Ano").Index)
        Frm_Ingreso_Cuotas.fra_ano.Visible = True
        Frm_Ingreso_Cuotas.fraSemana.Visible = False
    End If
    Frm_Ingreso_Cuotas.Cbo_Tipopago.Enabled = False
    BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Tipo_Pago").Index), 1, Frm_Ingreso_Cuotas.Cbo_Tipopago
    BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Clase_Planilla").Index), 1, Frm_Ingreso_Cuotas.Cbo_Clase
    Frm_Ingreso_Cuotas.Show 1
    

    mostrar
Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    ELIMINAR
    mostrar
Case "SALIR"
    Unload Me



End Select
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

 
strSQL = "Rh_Sm_Muestra_Detalle_Prestamo_Personal '" & scod_fabrica & "','" & stipo_trabajador & "','" & scod_trabajador & "','" & ssec & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
Txt_Monto.Text = GridEX1.Value(GridEX1.Columns("Monto_Prestamo").Index)
Txt_Monto1 = GridEX1.Value(GridEX1.Columns("Importe_Suma_Cuotas").Index)

GridEX1.Columns("Cod_Tipo_Periodo").Width = 0

GridEX1.Columns("Cod_Fabrica").Width = 0
GridEX1.Columns("Cod_Clase_Planilla").Width = 0
GridEX1.Columns("Tip_Trabajador").Width = 0
GridEX1.Columns("Cod_Trabajador").Width = 0
GridEX1.Columns("Sec").Width = 0
GridEX1.Columns("Importe_Suma_Cuotas").Width = 0
GridEX1.Columns("Cod_Tipo_Pago").Width = 0

GridEX1.Columns("Tipo_Perido").Width = 900
GridEX1.Columns("Tipo_Perido").Caption = "Clase Perido"
GridEX1.Columns("Tipo_Perido").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Ano").Width = 600
GridEX1.Columns("Ano").Caption = "Año"
GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Mes").Width = 600
GridEX1.Columns("Mes").Caption = "Periodo"
GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Cuota").Width = 600
GridEX1.Columns("Cuota").Caption = "#Cuota"
GridEX1.Columns("Cuota").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Monto").Width = 900
GridEX1.Columns("Monto").Caption = "Monto"
GridEX1.Columns("Monto").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Tipo_Pago").Width = 1200
GridEX1.Columns("Tipo_Pago").Caption = "Tipo Pago"
GridEX1.Columns("Tipo_Pago").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Num_Corre_Planilla_Pago").Width = 1000
GridEX1.Columns("Num_Corre_Planilla_Pago").Caption = "Planilla"
GridEX1.Columns("Num_Corre_Planilla_Pago").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Monto_Prestamo").Width = 1000
GridEX1.Columns("Monto_Prestamo").Caption = "Prestamo"
GridEX1.Columns("Monto_Prestamo").HeaderAlignment = jgexAlignCenter


    
    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub ELIMINAR()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar La Cuota De Este Trabajador"
    
    If MsgBox("Eliminar Esta Cuota Del Trabajador ", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Prestamo_Personal_Detalle 'D','" & scod_fabrica & "','" & stipo_trabajador & "','" & scod_trabajador & "','" & ssec & "','" & GridEX1.Value(GridEX1.Columns("Cuota").Index) & "','','','','" & GridEX1.Value(GridEX1.Columns("Monto").Index) & _
    "','',''"
 
    ExecuteSQL cCONNECT, strSQL
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub


