VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Detalle_Vacaciones 
   Caption         =   "Detalle Vacaciones Por Periodo"
   ClientHeight    =   4305
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11460
   LinkTopic       =   "Form1"
   ScaleHeight     =   4305
   ScaleWidth      =   11460
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   3735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11412
      Begin VB.Frame fraImporte 
         Caption         =   "Modificar Importe"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1572
         Left            =   240
         TabIndex        =   12
         Top             =   1440
         Width           =   4332
         Begin VB.Frame Frame2 
            Height          =   612
            Left            =   120
            TabIndex        =   13
            Top             =   240
            Width           =   3972
            Begin VB.TextBox txtImporteMod 
               Height          =   288
               Left            =   1800
               MaxLength       =   30
               TabIndex        =   14
               Text            =   "0"
               Top             =   240
               Width           =   1692
            End
            Begin VB.Label Label4 
               Caption         =   "Importe   :"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   252
               Left            =   120
               TabIndex        =   15
               Top             =   240
               Width           =   1452
            End
         End
         Begin FunctionsButtons.FunctButt FunctButt3 
            Height          =   516
            Left            =   840
            TabIndex        =   16
            Top             =   960
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Detalle_Vacaciones.frx":0000
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin VB.Frame fraVacaciones 
         Caption         =   "Vacaciones"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2412
         Left            =   4680
         TabIndex        =   3
         Top             =   600
         Width           =   6492
         Begin VB.Frame frass 
            Height          =   1452
            Left            =   120
            TabIndex        =   4
            Top             =   240
            Width           =   6252
            Begin MSComCtl2.DTPicker dtpFechaPago 
               Height          =   252
               Left            =   1680
               TabIndex        =   11
               Top             =   1020
               Width           =   1332
               _ExtentX        =   2355
               _ExtentY        =   450
               _Version        =   393216
               Format          =   114950145
               CurrentDate     =   39456
            End
            Begin VB.TextBox txtImporte 
               Height          =   288
               Left            =   1680
               MaxLength       =   30
               TabIndex        =   6
               Text            =   "0"
               Top             =   670
               Width           =   1692
            End
            Begin VB.TextBox txtPeriodo 
               Height          =   288
               Left            =   1680
               TabIndex        =   5
               Top             =   360
               Width           =   852
            End
            Begin VB.Label Label2 
               Caption         =   "Importe   :"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   252
               Left            =   120
               TabIndex        =   9
               Top             =   720
               Width           =   1452
            End
            Begin VB.Label Label1 
               Caption         =   "Periodo  :"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   252
               Left            =   120
               TabIndex        =   8
               Top             =   360
               Width           =   1332
            End
            Begin VB.Label Label3 
               Caption         =   "Fecha de Pago :"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   252
               Left            =   120
               TabIndex        =   7
               Top             =   1044
               Width           =   1452
            End
         End
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   516
            Left            =   1920
            TabIndex        =   10
            Top             =   1800
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Detalle_Vacaciones.frx":0093
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   3372
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   11172
         _ExtentX        =   19711
         _ExtentY        =   5953
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Detalle_Vacaciones.frx":0126
         Column(2)       =   "Frm_Detalle_Vacaciones.frx":01EE
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_Vacaciones.frx":0292
         FormatStyle(2)  =   "Frm_Detalle_Vacaciones.frx":03CA
         FormatStyle(3)  =   "Frm_Detalle_Vacaciones.frx":047A
         FormatStyle(4)  =   "Frm_Detalle_Vacaciones.frx":052E
         FormatStyle(5)  =   "Frm_Detalle_Vacaciones.frx":0606
         FormatStyle(6)  =   "Frm_Detalle_Vacaciones.frx":06BE
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_Vacaciones.frx":079E
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2640
      TabIndex        =   2
      Top             =   3720
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   900
      Custom          =   $"Frm_Detalle_Vacaciones.frx":0976
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_Detalle_Vacaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_fabrica As String
Public stip_trabajador As String
Public scod_trabajador As String

Public Sub mostrar()

On Error GoTo Fin

'strSQL = "Rh_Muestra_vacaciones_Trabajador '" & Scod_Fabrica & "','" & Stip_Trabajador & "','" & Scod_Trabajador & "'"

strSQL = "rh_muestra_vacaciones_descanso_pago_trabajador '" & scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.ColumnHeaderHeight = 500

GridEX1.Columns("Fec_Pago").Width = 1000
GridEX1.Columns("Fec_Pago").Caption = "Fecha Pago"

'Descanso_Fisico
GridEX1.Columns("Descanso_Fisico").Width = 1200
GridEX1.Columns("Descanso_Fisico").Caption = "Descanso Fisico"

GridEX1.Columns("Periodo").Width = 750
GridEX1.Columns("Intervalos").Width = 800

'Descanso_Inicio
GridEX1.Columns("Descanso_Inicio").Width = 1000
GridEX1.Columns("Descanso_Inicio").Caption = "Descanso Inicio"

GridEX1.Columns("Descanso_Fin").Width = 1000
GridEX1.Columns("Descanso_Fin").Caption = "Descanso Fin"

GridEX1.Columns("Num_Corre_Planilla").Width = 1200
GridEX1.Columns("Num_Corre_Planilla").Caption = "Corre. Planilla"


GridEX1.Columns("Apellido_Paterno").Width = 2000
GridEX1.Columns("Apellido_Paterno").Caption = "Apellido Paterno"

GridEX1.Columns("Apellido_Materno").Width = 2000
GridEX1.Columns("Apellido_Materno").Caption = "Apellido Materno"

GridEX1.Columns("Nombre_Trabajador").Width = 1800
GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre Trabajador"

GridEX1.Columns("Centro_Costo").Width = 1800
GridEX1.Columns("Centro_Costo").Caption = "Centro Costo"

GridEX1.Columns("Fec_Ingreso").Width = 1000
GridEX1.Columns("Fec_Ingreso").Caption = "Fecha Ingreso"

GridEX1.Columns("Fec_Cese").Width = 900
GridEX1.Columns("Fec_Cese").Caption = "Fecha Cese"

GridEX1.Columns("Periodo_V").Width = 900
GridEX1.Columns("Periodo_V").Caption = "Periodo_V"



'GridEX1.Columns("Cod_Fabrica").Width = 0
'
'GridEX1.Columns("Codigo").Width = 1000
'GridEX1.Columns("Codigo").Caption = "Codigo"
'GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Trabajador").Width = 2800
'GridEX1.Columns("Trabajador").Caption = "Apellidos y Nombres"
'GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Fec_Ingreso").Width = 1200
'GridEX1.Columns("Fec_Ingreso").Caption = "FecIngreso"
'GridEX1.Columns("Fec_Ingreso").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Periodo").Width = 1200
'GridEX1.Columns("Periodo").Caption = "Periodo"
'GridEX1.Columns("Periodo").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Fec_Pago").Width = 1000
'GridEX1.Columns("Fec_Pago").Caption = "FecPago"
'GridEX1.Columns("Fec_Pago").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Num_Corre_Planilla").Width = 1000
'GridEX1.Columns("Num_Corre_Planilla").Caption = "Planilla"
'GridEX1.Columns("Num_Corre_Planilla").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("Dias").Width = 500
'GridEX1.Columns("Dias").Caption = "Dias"
'GridEX1.Columns("Dias").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("Periodo").Width = 1200
'GridEX1.Columns("Periodo").Caption = "Periodo"
'GridEX1.Columns("Periodo").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("Ano").Width = 500
'GridEX1.Columns("Ano").Caption = "Ano"
'GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("Mes").Width = 500
'GridEX1.Columns("Mes").Caption = "Mes"
'GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Semana").Width = 500
'GridEX1.Columns("Semana").Caption = "Semana"
'GridEX1.Columns("Semana").HeaderAlignment = jgexAlignCenter
'
'
'
'GridEX1.Columns("Importe").Width = 1200
'GridEX1.Columns("Importe").Caption = "Importe"
'GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter
'
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub dtpFechaPago_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        Me.FunctButt2.SetFocus
    End If
End Sub

Private Sub Form_Load()
mostrar
fraVacaciones.Visible = False
fraImporte.Visible = False

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim fnuevo As Boolean
Dim clave As String

Select Case ActionName
Case "VERDETPAGOS"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_VerDetallePagos.sFabrica = scod_fabrica
    Frm_VerDetallePagos.sTipo = stip_trabajador
    Frm_VerDetallePagos.sCodigo = scod_trabajador
    Frm_VerDetallePagos.sPeriodo = GridEX1.Value(GridEX1.Columns("Periodo").Index)
    Frm_VerDetallePagos.Buscar
    Frm_VerDetallePagos.Show 1
Case "DESCANSO"

If GridEX1.RowCount = 0 Then

   Frm_Detalle_DescansoFisico.scod_fabrica = scod_fabrica
   Frm_Detalle_DescansoFisico.stip_trabajador = stip_trabajador
   Frm_Detalle_DescansoFisico.scod_trabajador = scod_trabajador
   Frm_Detalle_DescansoFisico.Caption = "Descanso Fisico :" & stip_trabajador & scod_trabajador & "  " & GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
   Frm_Detalle_DescansoFisico.mostrar
   Frm_Detalle_DescansoFisico.Show 1
Else

   Frm_Detalle_DescansoFisico.scod_fabrica = scod_fabrica
   Frm_Detalle_DescansoFisico.stip_trabajador = stip_trabajador
   Frm_Detalle_DescansoFisico.scod_trabajador = scod_trabajador
   Frm_Detalle_DescansoFisico.Txt_Periodo = GridEX1.Value(GridEX1.Columns("Periodo").Index)
   Frm_Detalle_DescansoFisico.Caption = "Descanso Fisico :" & stip_trabajador & scod_trabajador & "  " & GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
   Frm_Detalle_DescansoFisico.Sec_Periodo = GridEX1.Value(GridEX1.Columns("SecPeriodo").Index)
   'Frm_Detalle_DescansoFisico.destrabajador = GridEX1.Value(GridEX1.Columns("Trabajador").Index)
   Frm_Detalle_DescansoFisico.sPeriodo = GridEX1.Value(GridEX1.Columns("Periodo").Index)
   'Frm_Detalle_DescansoFisico.Caption = "Descanso Fisico :" & Stip_Trabajador & Scod_Trabajador & "  " & GridEX1.Value(GridEX1.Columns("Trabajador").Index)
   Frm_Detalle_DescansoFisico.mostrar
   Frm_Detalle_DescansoFisico.Show 1
   
End If
clave = GridEX1.Value(GridEX1.Columns("Periodo").Index)
mostrar
fnuevo = GridEX1.Find(GridEX1.Columns("Periodo").Index, jgexGreaterThanOrEqualTo, clave)
        
        
Case "MODIFICAR"
If GridEX1.RowCount = 0 Then Exit Sub
    If IsNull(GridEX1.Value(GridEX1.Columns("fec_PAGO").Index)) Then
    Frm_Modificar_FPago.DtInicio = Date
    Else
    Frm_Modificar_FPago.DtInicio = GridEX1.Value(GridEX1.Columns("fec_PAGO").Index)
    End If
    Frm_Modificar_FPago.scod_fabrica = scod_fabrica
    Frm_Modificar_FPago.sPeriodo = GridEX1.Value(GridEX1.Columns("Periodo").Index)
    Frm_Modificar_FPago.Stip_Planilla = stip_trabajador
    Frm_Modificar_FPago.stip_trabajador = stip_trabajador
    Frm_Modificar_FPago.scod_trabajador = scod_trabajador
    Frm_Modificar_FPago.Saccion = "U"
    Frm_Modificar_FPago.Show 1

clave = GridEX1.Value(GridEX1.Columns("Periodo").Index)
mostrar
fnuevo = GridEX1.Find(GridEX1.Columns("Periodo").Index, jgexGreaterThanOrEqualTo, clave)
        
Case "ADVACACIONES"
        
    txtPeriodo = ""
    Me.txtImporte = 0
    fraVacaciones.Visible = True
    txtPeriodo.SetFocus
    
Case "MODIMPORTE"
    If GridEX1.RowCount = 0 Then Exit Sub
    Me.fraImporte.Visible = True
    Me.txtImporteMod = GridEX1.Value(GridEX1.Columns("Importe").Index)
    Me.txtImporteMod.SetFocus
    
Case "ELIMINAR"
    Grabar3
    clave = GridEX1.Value(GridEX1.Columns("Periodo").Index)
    mostrar
    fnuevo = GridEX1.Find(GridEX1.Columns("Periodo").Index, jgexGreaterThanOrEqualTo, clave)
  
        
Case "SALIR"
    Unload Me

End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName
Case "GRABAR"
        Grabar
        mostrar
        Me.fraVacaciones.Visible = False
Case "CANCELAR"
        Me.fraVacaciones.Visible = False
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim fnuevo As Boolean
Dim clave As String
Select Case ActionName
    Case "GRABAR"
        Grabar2
        clave = GridEX1.Value(GridEX1.Columns("Periodo").Index)
        mostrar
        fnuevo = GridEX1.Find(GridEX1.Columns("Periodo").Index, jgexGreaterThanOrEqualTo, clave)
        Me.fraImporte.Visible = False
    Case "CANCELAR"
        Me.fraImporte.Visible = False
    End Select
End Sub

Private Sub txtImporte_GotFocus()
    SelectionText txtImporte
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Me.DTPFechaPago.SetFocus
    Else
        Call SoloNumeros(txtImporte, KeyAscii, True, 3, 13)
    End If
End Sub


Private Sub txtImporteMod_GotFocus()
 SelectionText txtImporteMod
End Sub

Private Sub txtImporteMod_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.FunctButt3.SetFocus
    End If
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.txtImporte.SetFocus
    End If
End Sub
Sub Grabar()
Dim SQL As String
On Error GoTo hand


 SQL = "rh_AdiccionaVacaciones '" & _
        scod_fabrica & "','" & _
        stip_trabajador & "','" & _
        scod_trabajador & "','" & _
        Me.txtPeriodo & "'," & _
        Me.txtImporte & ",'" & _
        Me.DTPFechaPago & "'"
        
 ExecuteCommandSQL cCONNECT, SQL
 MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
 
'   Frm_Detalle_DescansoFisico.scod_fabrica = scod_fabrica
'   Frm_Detalle_DescansoFisico.stip_trabajador = stip_trabajador
'   Frm_Detalle_DescansoFisico.scod_trabajador = scod_trabajador
'   Frm_Detalle_DescansoFisico.Txt_Periodo = Me.txtPeriodo
 '  Frm_Detalle_DescansoFisico.Caption = "Descanso Fisico :" & stip_trabajador & scod_trabajador & "  " & txtPeriodo
 '  Frm_Detalle_DescansoFisico.mostrar
 '  Frm_Detalle_DescansoFisico.FunctButt1_ActionClick 0, 0, "ADICIONAR"
 '  Frm_Detalle_DescansoFisico.Show 1
 
 
Exit Sub
hand:
    ErrorHandler Err, "Grabar Feriado"
End Sub
Sub Grabar2()
Dim SQL As String
On Error GoTo hand

 SQL = "Rh_Modifica_ImporteVacaciones '" & GridEX1.Value(GridEX1.Columns("Periodo").Index) & "','" & _
        scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & "'," & Me.txtImporteMod
 
Call ExecuteSQL(cCONNECT, SQL)
 
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Descanso Fisico"
End Sub

Sub Grabar3()
Dim SQL As String
On Error GoTo hand

 SQL = "UP_MAN_Rh_trabajador_Vacaciones '" & scod_fabrica & "','" & stip_trabajador & "','" & stip_trabajador & "','" & scod_trabajador & "','" & GridEX1.Value(GridEX1.Columns("Periodo").Index) & "','" & GridEX1.Value(GridEX1.Columns("SecPeriodo").Index) & "'"
 
Call ExecuteSQL(cCONNECT, SQL)
 
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Descanso Fisico"
End Sub

