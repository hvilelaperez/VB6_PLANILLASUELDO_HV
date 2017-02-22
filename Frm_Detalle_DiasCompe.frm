VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form Frm_Detalle_DiasCompe 
   Caption         =   "Detalle Dias Compensados"
   ClientHeight    =   4155
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8955
   LinkTopic       =   "Form1"
   ScaleHeight     =   4155
   ScaleWidth      =   8955
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   2310
      Left            =   7680
      TabIndex        =   2
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"Frm_Detalle_DiasCompe.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4215
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   7575
      Begin VB.Frame Fra_Dias 
         Height          =   3255
         Left            =   1560
         TabIndex        =   3
         Top             =   720
         Visible         =   0   'False
         Width           =   5175
         Begin VB.TextBox Txt_Observacion 
            Height          =   615
            Left            =   1320
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   19
            Top             =   2040
            Width           =   3735
         End
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   1320
            TabIndex        =   15
            Top             =   1680
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   23461889
            CurrentDate     =   38673
         End
         Begin VB.TextBox Txt_Nombre 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   1320
            TabIndex        =   9
            Top             =   1320
            Width           =   3735
         End
         Begin VB.TextBox Txt_Materno 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   1320
            TabIndex        =   8
            Top             =   960
            Width           =   3735
         End
         Begin VB.CommandButton Command3 
            Caption         =   "&Cancelar"
            Height          =   375
            Left            =   2760
            TabIndex        =   7
            Top             =   2760
            Width           =   855
         End
         Begin VB.CommandButton Command2 
            Caption         =   "&Aceptar"
            Height          =   375
            Left            =   1680
            TabIndex        =   6
            Top             =   2760
            Width           =   855
         End
         Begin VB.TextBox Txt_Codigo 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   1320
            TabIndex        =   5
            Top             =   240
            Width           =   1335
         End
         Begin VB.TextBox Txt_Trabajador 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   1320
            TabIndex        =   4
            Top             =   600
            Width           =   3735
         End
         Begin MSComCtl2.DTPicker DTPicker2 
            Height          =   300
            Left            =   3600
            TabIndex        =   17
            Top             =   1680
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   23461889
            CurrentDate     =   38673
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Observaciones"
            Height          =   195
            Left            =   120
            TabIndex        =   18
            Top             =   2040
            Width           =   1065
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Fin"
            Height          =   195
            Left            =   2760
            TabIndex        =   16
            Top             =   1680
            Width           =   705
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Inicio"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   1680
            Width           =   870
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Nombre"
            Height          =   195
            Left            =   120
            TabIndex        =   13
            Top             =   1320
            Width           =   555
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Apellido Materno"
            Height          =   195
            Left            =   120
            TabIndex        =   12
            Top             =   960
            Width           =   1185
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Codigo"
            Height          =   195
            Left            =   120
            TabIndex        =   11
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Apellido Paterno"
            Height          =   195
            Left            =   120
            TabIndex        =   10
            Top             =   600
            Width           =   1155
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   3975
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   7011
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
         Column(1)       =   "Frm_Detalle_DiasCompe.frx":012C
         Column(2)       =   "Frm_Detalle_DiasCompe.frx":01F4
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_DiasCompe.frx":0298
         FormatStyle(2)  =   "Frm_Detalle_DiasCompe.frx":03D0
         FormatStyle(3)  =   "Frm_Detalle_DiasCompe.frx":0480
         FormatStyle(4)  =   "Frm_Detalle_DiasCompe.frx":0534
         FormatStyle(5)  =   "Frm_Detalle_DiasCompe.frx":060C
         FormatStyle(6)  =   "Frm_Detalle_DiasCompe.frx":06C4
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_DiasCompe.frx":07A4
      End
   End
End
Attribute VB_Name = "Frm_Detalle_DiasCompe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Stip_trabajador As String
Public scod_trabajador As String
Public ano As String
Public STxt_Trabajador As String
Public STxt_Materno As String
Public STxt_Nombre As String
Public strSQL As String
Public Saccion As String
Public sec As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "SALIR"
        Unload Me

End Select
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

    strSQL = "rh_Muestra_Dias_Compensado  '002','" & Stip_trabajador & "','" & scod_trabajador & "','" & ano & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    
       
    GridEX1.Columns("Cod_Fabrica").Width = 0
    
    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Tip_Trabajador").Width = 0
    GridEX1.Columns("Cod_Trabajador").Width = 0
    
    
    GridEX1.Columns("Nombre_Trabajador").Width = 0
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Secuencia").Width = 500
    GridEX1.Columns("Secuencia").Caption = "Sec"
    GridEX1.Columns("Secuencia").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Ano").Width = 600
    GridEX1.Columns("Ano").Caption = "Año"
    GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Paterno").Width = 0
    GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Materno").Width = 0
    GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
    
    
   
    GridEX1.Columns("Dia_Inicio").Width = 1000
    GridEX1.Columns("Dia_Inicio").Caption = "FecInicio"
    GridEX1.Columns("Dia_Inicio").HeaderAlignment = jgexAlignCenter


    GridEX1.Columns("Dia_Fin").Width = 1000
    GridEX1.Columns("Dia_Fin").Caption = "FechFin"
    GridEX1.Columns("Dia_Fin").HeaderAlignment = jgexAlignCenter

    
    
    'GridEX1.Columns("Codigo").Caption = "Codigo"
    'GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
        

    
    
    

    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Command2_Click()
Grabar
Fra_Dias.Visible = False
mostrar

End Sub

Private Sub Command3_Click()
Fra_Dias.Visible = False
End Sub

Private Sub Form_Load()
DTPicker1.Value = Date
DTPicker2.Value = Date
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        Saccion = "I"
        DTPicker1.Value = Date
        DTPicker2.Value = Date
        Fra_Dias.Visible = True
        Txt_Codigo = Stip_trabajador + "-" + scod_trabajador
        Txt_Trabajador = STxt_Trabajador
        Txt_Materno = STxt_Materno
        Txt_Nombre = STxt_Nombre
        Txt_Observacion = ""
    Case "MODIFICAR"
        Saccion = "U"
        Fra_Dias.Visible = True
        Txt_Codigo = Stip_trabajador + "-" + scod_trabajador
        Txt_Trabajador = STxt_Trabajador
        Txt_Materno = STxt_Materno
        Txt_Nombre = STxt_Nombre
        DTPicker1.Value = GridEX1.Value(GridEX1.Columns("Dia_Inicio").Index)
        DTPicker2.Value = GridEX1.Value(GridEX1.Columns("Dia_Fin").Index)
        Txt_Observacion = GridEX1.Value(GridEX1.Columns("Observaciones").Index)
        sec = GridEX1.Value(GridEX1.Columns("Secuencia").Index)
        DTPicker1.SetFocus

    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        ELIMINAR
        mostrar
    
    Case "SALIR"
        Unload Me

End Select
End Sub
Sub Grabar()
Dim sRows As Integer
On Error GoTo hand


strSQL = "EXEC Rh_Up_Actualiza_DiasCompensados '" & Saccion & "','002','" & Stip_trabajador & "','" & scod_trabajador & "','" & ano & "','" & sec & "','" & DTPicker1 & _
"','" & DTPicker2 & "','" & Txt_Observacion & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)
          
Exit Sub
hand:
    ErrorHandler Err, "Dias Compensados"
End Sub

Private Sub ELIMINAR()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar Periodo Dias Compensados Vacaciones"
    
    If MsgBox("Eliminar este Dia De Compensacion", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Actualiza_DiasCompensados 'D','002','" & GridEX1.Value(GridEX1.Columns("tip_trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("Secuencia").Index) & "','" & DTPicker1 & _
    "','" & DTPicker2 & "','" & Txt_Observacion & "'"

 
    ExecuteSQL cCONNECT, strSQL
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub


Private Sub Txt_Observacion_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Command2.SetFocus
End If

End Sub
