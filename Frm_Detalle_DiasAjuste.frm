VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Detalle_DiasAjuste 
   Caption         =   "Dias Ajuste"
   ClientHeight    =   4335
   ClientLeft      =   3510
   ClientTop       =   4350
   ClientWidth     =   9090
   LinkTopic       =   "Form1"
   ScaleHeight     =   4335
   ScaleWidth      =   9090
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2310
      Left            =   7800
      TabIndex        =   1
      Top             =   480
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"Frm_Detalle_DiasAjuste.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4335
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7695
      Begin VB.Frame Fra_Dias 
         Caption         =   "Dias Ajustados"
         Height          =   3015
         Left            =   1080
         TabIndex        =   3
         Top             =   960
         Visible         =   0   'False
         Width           =   5055
         Begin VB.CheckBox Check1 
            Caption         =   "Ajuste"
            Height          =   255
            Left            =   2520
            TabIndex        =   20
            Top             =   2160
            Width           =   1455
         End
         Begin VB.TextBox Txt_Periodo 
            Height          =   285
            Left            =   1440
            MaxLength       =   4
            TabIndex        =   19
            Top             =   2160
            Width           =   735
         End
         Begin VB.TextBox Txt_Trabajador 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1440
            TabIndex        =   10
            Top             =   720
            Width           =   3375
         End
         Begin VB.TextBox Txt_Codigo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1440
            TabIndex        =   9
            Top             =   360
            Width           =   1335
         End
         Begin VB.TextBox Txt_Dias 
            Height          =   300
            Left            =   1440
            TabIndex        =   8
            Top             =   1800
            Width           =   735
         End
         Begin VB.CommandButton Command2 
            Caption         =   "&Aceptar"
            Height          =   375
            Left            =   1320
            TabIndex        =   7
            Top             =   2520
            Width           =   855
         End
         Begin VB.CommandButton Command3 
            Caption         =   "&Cancelar"
            Height          =   375
            Left            =   2400
            TabIndex        =   6
            Top             =   2520
            Width           =   855
         End
         Begin VB.TextBox Txt_Materno 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1440
            TabIndex        =   5
            Top             =   1080
            Width           =   3375
         End
         Begin VB.TextBox Txt_Nombre 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1440
            TabIndex        =   4
            Top             =   1440
            Width           =   3375
         End
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   285
            Left            =   3360
            TabIndex        =   17
            Top             =   1800
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   23920643
            CurrentDate     =   37887
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Periodo"
            Height          =   195
            Left            =   120
            TabIndex        =   18
            Top             =   2160
            Width           =   540
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Apellido Paterno"
            Height          =   195
            Left            =   120
            TabIndex        =   16
            Top             =   720
            Width           =   1155
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Codigo"
            Height          =   195
            Left            =   120
            TabIndex        =   15
            Top             =   360
            Width           =   495
         End
         Begin VB.Label Label6 
            Caption         =   "Dias Ajustados"
            Height          =   255
            Left            =   120
            TabIndex        =   14
            Top             =   1800
            Width           =   1095
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Apellido Materno"
            Height          =   195
            Left            =   120
            TabIndex        =   13
            Top             =   1080
            Width           =   1185
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Nombre"
            Height          =   195
            Left            =   120
            TabIndex        =   12
            Top             =   1440
            Width           =   555
         End
         Begin VB.Label Label9 
            Caption         =   "Año-Mes"
            Height          =   255
            Left            =   2520
            TabIndex        =   11
            Top             =   1800
            Width           =   735
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4095
         Left            =   0
         TabIndex        =   2
         Top             =   120
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   7223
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
         Column(1)       =   "Frm_Detalle_DiasAjuste.frx":012C
         Column(2)       =   "Frm_Detalle_DiasAjuste.frx":01F4
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_DiasAjuste.frx":0298
         FormatStyle(2)  =   "Frm_Detalle_DiasAjuste.frx":03D0
         FormatStyle(3)  =   "Frm_Detalle_DiasAjuste.frx":0480
         FormatStyle(4)  =   "Frm_Detalle_DiasAjuste.frx":0534
         FormatStyle(5)  =   "Frm_Detalle_DiasAjuste.frx":060C
         FormatStyle(6)  =   "Frm_Detalle_DiasAjuste.frx":06C4
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_DiasAjuste.frx":07A4
      End
   End
End
Attribute VB_Name = "Frm_Detalle_DiasAjuste"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public STxt_Trabajador As String
Public STxt_Materno As String
Public STxt_Nombre As String
Public strSQL As String
Public stip_trabajador As String
Public sCod_trabajador As String
Dim fecha As Date

Dim Saccion As String


Private Sub Command2_Click()
Grabar
Fra_Dias.Visible = False
mostrar
End Sub

Private Sub Command3_Click()
Fra_Dias.Visible = False
End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    KeyAscii = 0
    Txt_Periodo.SetFocus
End If
End Sub

Private Sub Form_Load()
DTPicker1.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Saccion = "I"
    Fra_Dias.Visible = True
    Txt_Codigo = stip_trabajador + "-" + sCod_trabajador
    Txt_Trabajador = STxt_Trabajador
    Txt_Materno = STxt_Materno
    Txt_Nombre = STxt_Nombre
    Txt_Dias.SetFocus
    
    
    
Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    ELIMINAR
    mostrar
Case "MODIFICAR"
    Saccion = "U"
    If GridEX1.RowCount = 0 Then Exit Sub
    
    Txt_Codigo = stip_trabajador + "-" + sCod_trabajador
    Txt_Trabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
    Txt_Materno = RTrim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index))
    Txt_Nombre = RTrim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
    fecha = "01" + "/" + RTrim(GridEX1.Value(GridEX1.Columns("mes").Index)) + "/" + RTrim(GridEX1.Value(GridEX1.Columns("ano").Index))
    Txt_Periodo = RTrim(GridEX1.Value(GridEX1.Columns("Periodo").Index))
    
    If GridEX1.Value(GridEX1.Columns("Flg_Ajuste").Index) = "S" Then
        Check1.Value = Checked
    Else
        Check1.Value = Unchecked
    End If

    Check1.Enabled = True
    DTPicker1.Enabled = False
    DTPicker1.Value = fecha

    
    Fra_Dias.Visible = True


Case "SALIR"
    Unload Me

End Select
End Sub

Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC Rh_Up_Actualiza_DiasVacaciones '" & Saccion & "','" & Format(DTPicker1, "yyyy") & "','" & Format(DTPicker1, "mm") & "','002','" & stip_trabajador & "','" & sCod_trabajador & "','" & Txt_Dias & "','" & Txt_Periodo & "','" & IIf(Check1, "S", "N") & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)
          
Exit Sub
hand:
    ErrorHandler Err, "Dias Ajustados"
End Sub

Private Sub Txt_Dias_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
   DTPicker1.SetFocus
Else
    Call SoloNumeros(Txt_Dias, KeyAscii, False, 0)
End If

End Sub

Public Sub mostrar()
On Error GoTo Fin

   strSQL = "Rh_Muestra__Dias_Ajustado_Vacaciones '002','" & stip_trabajador & "','" & sCod_trabajador & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    
    
        
    GridEX1.Columns("Ano").Width = 800
    GridEX1.Columns("Ano").Caption = "Año"
    GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Mes").Width = 800
    GridEX1.Columns("Mes").Caption = "Mes"
    GridEX1.Columns("Mes").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Dias_Ajuste").Width = 800
    GridEX1.Columns("Dias_Ajuste").Caption = "Dias"
    GridEX1.Columns("Dias_Ajuste").HeaderAlignment = jgexAlignCenter
    
    
    
    
    
    GridEX1.Columns("Apellido_Paterno").Width = 0
    GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Apellido_Materno").Width = 0
    GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
  
    GridEX1.Columns("Nombre_Trabajador").Width = 0
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter

    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub ELIMINAR()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar Año-Mes Dias Ajustados Vacaciones"
    
    If MsgBox("Eliminar este Dia De Ajuste", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Actualiza_DiasVacaciones 'D','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("mes").Index) & "','002','" & stip_trabajador & "','" & sCod_trabajador & "','" & Txt_Dias & "','',''"
 
    ExecuteSQL cCONNECT, strSQL
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub



Private Sub Txt_Periodo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Check1.SetFocus
End If
End Sub
