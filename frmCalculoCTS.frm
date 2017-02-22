VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmCalculoCTS 
   Caption         =   "Depósitos de Compensación Por Tiempo de Servicios"
   ClientHeight    =   8370
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13050
   LinkTopic       =   "Form1"
   ScaleHeight     =   8370
   ScaleWidth      =   13050
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1050
      Left            =   15
      TabIndex        =   9
      Top             =   0
      Width           =   12975
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   6780
         MaxLength       =   4
         TabIndex        =   5
         Top             =   240
         Width           =   585
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   0
         Top             =   240
         Width           =   585
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1920
         TabIndex        =   1
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox txtTipo_Des 
         Height          =   285
         Left            =   1920
         TabIndex        =   3
         Top             =   600
         Width           =   3705
      End
      Begin VB.TextBox txtTipo_Cod 
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   2
         Top             =   600
         Width           =   585
      End
      Begin FunctionsButtons.FunctButt FunBuscar 
         Height          =   495
         Left            =   11520
         TabIndex        =   4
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año :"
         Height          =   195
         Left            =   5985
         TabIndex        =   12
         Top             =   285
         Width           =   375
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   285
         TabIndex        =   11
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Tipo :"
         Height          =   195
         Left            =   285
         TabIndex        =   10
         Top             =   600
         Width           =   405
      End
   End
   Begin VB.Frame Frame2 
      Height          =   6630
      Left            =   0
      TabIndex        =   8
      Top             =   1080
      Width           =   12975
      Begin VB.PictureBox FrmGenerarTelecredito 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2970
         Left            =   3510
         ScaleHeight     =   2940
         ScaleWidth      =   6015
         TabIndex        =   20
         Top             =   2340
         Visible         =   0   'False
         Width           =   6045
         Begin VB.PictureBox Frm1 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   2850
            Left            =   -15
            ScaleHeight     =   2820
            ScaleWidth      =   6015
            TabIndex        =   21
            Top             =   225
            Width           =   6045
            Begin VB.CommandButton CmdGenerarTelecreditoCerrar 
               Caption         =   "&Cerrar"
               Height          =   310
               Left            =   4170
               TabIndex        =   22
               Top             =   2250
               Width           =   1335
            End
            Begin VB.Image ImgInterbank 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   525
               Left            =   120
               MouseIcon       =   "frmCalculoCTS.frx":0000
               MousePointer    =   99  'Custom
               Picture         =   "frmCalculoCTS.frx":030A
               Stretch         =   -1  'True
               ToolTipText     =   "Generar Telecredito >> Interbank <<"
               Top             =   1470
               Width           =   2055
            End
            Begin VB.Image ImgPichincha 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   525
               Left            =   4290
               MouseIcon       =   "frmCalculoCTS.frx":2340
               MousePointer    =   99  'Custom
               Picture         =   "frmCalculoCTS.frx":264A
               Stretch         =   -1  'True
               ToolTipText     =   "Generar Archivo >> BANCO PICHINCHA <<"
               Top             =   870
               Width           =   1590
            End
            Begin VB.Line Line1 
               BorderColor     =   &H80000011&
               Index           =   0
               X1              =   0
               X2              =   6030
               Y1              =   270
               Y2              =   270
            End
            Begin VB.Label Lbl1 
               Alignment       =   2  'Center
               Caption         =   "GENERAR PAGO MASIVO"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   180
               Index           =   0
               Left            =   0
               TabIndex        =   25
               Top             =   60
               Width           =   5970
            End
            Begin VB.Image ImgBCP 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   495
               Left            =   120
               MouseIcon       =   "frmCalculoCTS.frx":5D36
               MousePointer    =   99  'Custom
               Picture         =   "frmCalculoCTS.frx":6040
               ToolTipText     =   "Generar Archivo >> BCP <<"
               Top             =   900
               Width           =   2070
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "SELECCIONE LA ENTIDAD BANCARIA :"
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
               Left            =   135
               TabIndex        =   24
               Top             =   510
               Width           =   2955
            End
            Begin VB.Line Line1 
               BorderColor     =   &H80000011&
               Index           =   1
               X1              =   0
               X2              =   6030
               Y1              =   2130
               Y2              =   2130
            End
            Begin VB.Label Lbl1 
               AutoSize        =   -1  'True
               Caption         =   "UBICACION : C:\"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000010&
               Height          =   165
               Index           =   2
               Left            =   195
               TabIndex        =   23
               Top             =   2265
               Width           =   1275
            End
            Begin VB.Image ImgBBVA 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   525
               Left            =   2250
               MouseIcon       =   "frmCalculoCTS.frx":91EA
               MousePointer    =   99  'Custom
               Picture         =   "frmCalculoCTS.frx":94F4
               Stretch         =   -1  'True
               ToolTipText     =   "Generar Archivo>> BBVA Continental <<"
               Top             =   870
               Width           =   1980
            End
         End
      End
      Begin VB.Frame fraGenerarTelecredito 
         Caption         =   "Generar Telecredito"
         Height          =   1815
         Left            =   3420
         TabIndex        =   13
         Top             =   1890
         Width           =   6255
         Begin VB.Frame Frame3 
            Height          =   735
            Left            =   120
            TabIndex        =   15
            Top             =   240
            Width           =   6015
            Begin VB.TextBox txtDesMoneda 
               Height          =   285
               Left            =   2880
               TabIndex        =   18
               Top             =   240
               Width           =   1935
            End
            Begin VB.TextBox txtCodMoneda 
               Height          =   285
               Left            =   2280
               TabIndex        =   17
               Text            =   "USD"
               Top             =   240
               Width           =   615
            End
            Begin VB.Label Label2 
               Caption         =   "Moneda Origen :"
               Height          =   255
               Left            =   600
               TabIndex        =   16
               Top             =   240
               Width           =   1695
            End
         End
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   510
            Left            =   1080
            TabIndex        =   14
            Top             =   1080
            Width           =   3735
            _ExtentX        =   6588
            _ExtentY        =   900
            Custom          =   $"frmCalculoCTS.frx":A223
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
         Height          =   6285
         Left            =   90
         TabIndex        =   6
         Top             =   210
         Width           =   12765
         _ExtentX        =   22516
         _ExtentY        =   11086
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmCalculoCTS.frx":A32F
         Column(2)       =   "frmCalculoCTS.frx":A3F7
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCalculoCTS.frx":A49B
         FormatStyle(2)  =   "frmCalculoCTS.frx":A5D3
         FormatStyle(3)  =   "frmCalculoCTS.frx":A683
         FormatStyle(4)  =   "frmCalculoCTS.frx":A737
         FormatStyle(5)  =   "frmCalculoCTS.frx":A80F
         FormatStyle(6)  =   "frmCalculoCTS.frx":A8C7
         ImageCount      =   0
         PrinterProperties=   "frmCalculoCTS.frx":A9A7
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   0
      TabIndex        =   7
      Top             =   7770
      Width           =   13005
      _ExtentX        =   22939
      _ExtentY        =   900
      Custom          =   $"frmCalculoCTS.frx":AB7F
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   45
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   0
      TabIndex        =   19
      Top             =   8370
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   900
      Custom          =   $"frmCalculoCTS.frx":AE8D
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   45
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   90
      Top             =   7830
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCalculoCTS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Dim TotalControl As Double

Private Sub Form_Load()
Dim sSeguridad  As String

txtAno.Text = Year(Date)
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad

FunctButt2.FunctionsUser = sSeguridad
fraGenerarTelecredito.Visible = False
    
End Sub

Public Sub Buscar()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "RH_Consulta_Depositos_CTS  '" & Txtcod_Fabrica & "','" & txtTipo_Cod.Text & "','" & txtAno.Text & "','" & vusu & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    'GridEX1.Columns("Fec_Hora_Fin_Calculo").Width = 1300
    'GridEX1.Columns("Fec_Hora_Fin_Calculo").Caption = "FecFinCalculo"
    'GridEX1.Columns("Fec_Hora_Fin_Calculo").HeaderAlignment = jgexAlignCenter
    
    
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub FunBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Load frmAddDepositoCTS
            frmAddDepositoCTS.Saccion = "I"
            Set frmAddDepositoCTS.oParent = Me
            frmAddDepositoCTS.Scod_Fabrica = Txtcod_Fabrica.Text
            frmAddDepositoCTS.sTIPO_PLANILLA = txtTipo_Cod.Text
            frmAddDepositoCTS.Show vbModal
            Set frmAddDepositoCTS = Nothing
        Case "MODIFICAR"
            Load frmAddDepositoCTS
            frmAddDepositoCTS.Saccion = "U"
            frmAddDepositoCTS.Scod_Fabrica = GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index)
            frmAddDepositoCTS.sNUM_CORRE_CTS = GridEX1.Value(GridEX1.Columns("NUM_CORRE_CTS").Index)
            frmAddDepositoCTS.sTIPO_PLANILLA = GridEX1.Value(GridEX1.Columns("TIPO_PLANILLA").Index)
            Set frmAddDepositoCTS.oParent = Me
            CargarDatos
            frmAddDepositoCTS.dtpFec_Inicio.Enabled = False
            frmAddDepositoCTS.dtpFec_Final.Enabled = False
            frmAddDepositoCTS.Show vbModal
            Set frmAddDepositoCTS = Nothing
        Case "CALCULAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Calcular
        Case "REVERTIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            RevertirCalculo
        Case "TAREO"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmTareoCTS
            frmTareoCTS.sTipo = txtTipo_Cod.Text
            frmTareoCTS.Scod_Fabrica = Txtcod_Fabrica.Text
            If txtTipo_Cod = "E" Then
            frmTareoCTS.Frame2.Caption = "Planilla De Empleados"
            frmTareoCTS.Caption = "Tareo CTS de Empleados Periodo :" & GridEX1.Value(GridEX1.Columns("Fec_Inicio_Periodo").Index) & " - " & GridEX1.Value(GridEX1.Columns("Fec_Fin_Periodo").Index)
            End If
            If txtTipo_Cod = "O" Then
            frmTareoCTS.Frame2.Caption = "Planilla De Obreros"
            frmTareoCTS.Caption = "Tareo CTS De Obreros Periodo :" & GridEX1.Value(GridEX1.Columns("Fec_Inicio_Periodo").Index) & " - " & GridEX1.Value(GridEX1.Columns("Fec_Fin_Periodo").Index)
            End If
            frmTareoCTS.Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_cts").Index)
            
            'If txtTipo_Cod = "O" And Txtcod_Fabrica = "001" Then
            '    frmTareoCTS.SanoSemana = GridEX1.Value(GridEX1.Columns("Ano").Index) + GridEX1.Value(GridEX1.Columns("Mes").Index)
            'Else
                frmTareoCTS.SANO = txtAno.Text
                
                
            
            'End If
            frmTareoCTS.Show vbModal
            Set frmTareoCTS = Nothing

        Case "CONSULTAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load FrmCTS
            FrmCTS.Txtcod_Fabrica.Text = Txtcod_Fabrica.Text
            FrmCTS.TxtNom_Fabrica = TxtNom_Fabrica.Text
            FrmCTS.txtTipo_Cod.Text = txtTipo_Cod.Text
            FrmCTS.txtTipo_Des = txtTipo_Des.Text
            FrmCTS.TxtTip_Trabajador = txtTipo_Cod.Text
            FrmCTS.txtPeriodo_Cod.Text = GridEX1.Value(GridEX1.Columns("NUM_CORRE_CTS").Index)
            FrmCTS.txtPeriodo_Des.Text = GridEX1.Value(GridEX1.Columns("Obsevaciones").Index)
            FrmCTS.Show vbModal
            Set FrmCTS = Nothing
        Case "ADICIONALES"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmCTSAdicionales
            frmCTSAdicionales.sTipo = txtTipo_Cod.Text
            frmCTSAdicionales.Scod_Fabrica = Txtcod_Fabrica.Text
            If txtTipo_Cod = "E" Then
            frmCTSAdicionales.Frame2.Caption = "Planilla De Empleados"
            frmCTSAdicionales.Caption = "Tareo CTS de Empleados Periodo :" & GridEX1.Value(GridEX1.Columns("Fec_Inicio_Periodo").Index) & " - " & GridEX1.Value(GridEX1.Columns("Fec_Fin_Periodo").Index)
            End If
            If txtTipo_Cod = "O" Then
            frmCTSAdicionales.Frame2.Caption = "Planilla De Obreros"
            frmCTSAdicionales.Caption = "Tareo CTS De Obreros Periodo :" & GridEX1.Value(GridEX1.Columns("Fec_Inicio_Periodo").Index) & " - " & GridEX1.Value(GridEX1.Columns("Fec_Fin_Periodo").Index)
            End If
            frmCTSAdicionales.Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_cts").Index)
            
            'If txtTipo_Cod = "O" And Txtcod_Fabrica = "001" Then
            '    frmCTSAdicionales.SanoSemana = GridEX1.Value(GridEX1.Columns("Ano").Index) + GridEX1.Value(GridEX1.Columns("Mes").Index)
            'Else
                frmCTSAdicionales.SANO = txtAno.Text
            
            'End If
            frmCTSAdicionales.Show vbModal
            Set frmCTSAdicionales = Nothing
            
        Case "GENERARTXT"
            If GridEX1.RowCount = 0 Then Exit Sub
            FrmGenerarTelecredito.Visible = True
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    'Buscar
    Select Case ActionName
            Case "GETELECREDITO"
                GENERA_DATAT ("1")
                fraGenerarTelecredito.Visible = False
            Case "GEEXCEL"
                Reporte
            Case "CANCELAR"
                    fraGenerarTelecredito.Visible = False
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GTELECREDITO"
            If GridEX1.RowCount = 0 Then Exit Sub
            fraGenerarTelecredito.Visible = True
            Me.txtCodMoneda = "USD"
            Me.txtDesMoneda = "Dolares Americanos"
            Me.txtCodMoneda.SetFocus
        Case "FINTELE"
            FinTelecredito
            Aviso "Se concluyó proceso de Telecrédito .", 2
    End Select
End Sub

Private Sub ImgBBVA_Click()
'    If MsgBox("¿Desea Generar el Archivo de BBVA Continental?", vbQuestion + vbYesNo, "Generar Archivo BBVA Continental") = vbNo Then Exit Sub
'    Call TelecreditoCTS("02")
    Call TelecreditoBBVA
End Sub

Private Sub ImgBCP_Click()
    If MsgBox("¿Desea Generar el Archivo de BCP?", vbQuestion + vbYesNo, "Generar Archivo BCP") = vbNo Then Exit Sub
    Call TelecreditoCTS("06")
End Sub

Private Sub CmdGenerarTelecreditoCerrar_Click()
    FrmGenerarTelecredito.Visible = False
End Sub

Private Sub ImgInterbank_Click()
    Call TelecreditoINTERBANK
End Sub

Private Sub ImgPichincha_Click()
    If MsgBox("¿Desea Generar el Archivo de Banco Pichincha?", vbQuestion + vbYesNo, "Generar Archivo Banco Pichincha") = vbNo Then Exit Sub
    Call TelecreditoCTS("03")
End Sub

Private Sub txtAno_Change()
GridEX1.ClearFields
End Sub

Private Sub Txtcod_Fabrica_Change()
    GridEX1.ClearFields
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Fabrica", "Nom_Fabrica", "Tg_Empresa Where ", Txtcod_Fabrica, TxtNom_Fabrica, 1, Me)
End Sub

Private Sub txtCodMoneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodMoneda.Text) = "" Then
            Call Me.BuscaMoneda(3)
        Else
            Call Me.BuscaMoneda(1)
        End If
    End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Fabrica", "Nom_Fabrica", "Tg_Empresa Where ", Txtcod_Fabrica, TxtNom_Fabrica, 2, Me)
End Sub

Private Sub txtTipo_Cod_Change()
GridEX1.ClearFields
End Sub

Private Sub txtTipo_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Tip_Trabajador", "Des_Trabajador", "TG_TipOpe Where ", txtTipo_Cod, txtTipo_Des, 1, Me)
    FunBuscar.SetFocus
  End If
  
End Sub

Private Sub txtTipo_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Tip_Trabajador", "Des_Trabajador", "TG_TipOpe Where ", txtTipo_Cod, txtTipo_Des, 2, Me)
    
  End If
End Sub



Sub Calcular()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "Rh_Genera_CTS_HIALPESA  '" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("tipo_planilla").Index) & "','" & GridEX1.Value(GridEX1.Columns("num_corre_cts").Index) & "','" & vusu & "','" & ComputerName() & "'"

    ExecuteSQL cCONNECT, strSQL
    Aviso "Proceso culminó Satisfactoriamente ", 2
    
    Buscar
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub RevertirCalculo()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "Rh_Revertir_Calculo_CTS_HIALPESA  '" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("tipo_planilla").Index) & "','" & GridEX1.Value(GridEX1.Columns("num_corre_cts").Index) & "','" & vusu & "','" & ComputerName() & "'"

    ExecuteSQL cCONNECT, strSQL
    Aviso "Proceso culminó Satisfactoriamente ", 2
    Buscar
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub CargarDatos()
    frmAddDepositoCTS.dtpFec_Inicio.Value = GridEX1.Value(GridEX1.Columns("Fec_Inicio_periodo").Index)
    frmAddDepositoCTS.dtpFec_Final.Value = GridEX1.Value(GridEX1.Columns("Fec_Fin_Periodo").Index)
    frmAddDepositoCTS.dtpFec_Emision.Value = GridEX1.Value(GridEX1.Columns("Fec_Emision").Index)
    frmAddDepositoCTS.txtTipoCambio.Text = GridEX1.Value(GridEX1.Columns("Tip_Cambio").Index)
    frmAddDepositoCTS.txtObservaciones.Text = GridEX1.Value(GridEX1.Columns("Obsevaciones").Index)
    frmAddDepositoCTS.dtpAnoMesIniPromedios.Value = Mid(GridEX1.Value(GridEX1.Columns("AnoMes_InicioPromedios").Index), 1, 4) & "/" & Mid(GridEX1.Value(GridEX1.Columns("AnoMes_InicioPromedios").Index), 5, 2) & "/" & "01"
    'frmAddDepositoCTS.dtpAnoMesTopePromedios.Value = Mid(GridEX1.Value(GridEX1.Columns("AnoMes_InicioPromedios").Index), 1, 4) & "/" & Mid(GridEX1.Value(GridEX1.Columns("AnoMes_TopePromedios").Index), 5, 2) & "/" & "01"
    frmAddDepositoCTS.dtpAnoMesTopePromedios.Value = Mid(GridEX1.Value(GridEX1.Columns("AnoMes_TopePromedios").Index), 1, 4) & "/" & Mid(GridEX1.Value(GridEX1.Columns("AnoMes_TopePromedios").Index), 5, 2) & "/" & "01"
End Sub
Public Sub BuscaMoneda(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
Dim strSQL As String
    
    strSQL = " SELECT RTRIM(Cod_Moneda) as 'Codigo' , RTRIM(Nom_Moneda) AS 'Descripción' FROM tg_moneda where "
    txtCodMoneda = Trim(txtCodMoneda)
    txtDesMoneda = Trim(txtDesMoneda)

    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_Moneda   like '%" & Trim(txtCodMoneda.Text) & "%'  "
    Case 2: strSQL = strSQL & " Nom_Moneda  like '%" & Trim(txtDesMoneda.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Moneda) as 'Codigo' , RTRIM(Nom_Moneda) AS 'Descripción' FROM tg_moneda  "
    End Select
    
    
    txtCodMoneda = ""
    txtDesMoneda = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
         Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            txtCodMoneda = RTrim(Codigo)
            txtDesMoneda = RTrim(Descripcion)
            FunctButt2.SetFocus
        End If
                    
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Function GENERA_DATAT(Opcion As String)

On Error GoTo errx
Dim MRS As ADODB.Recordset
Dim strSQL As String
Dim cn As New ADODB.Connection

cn.Open cCONNECT

Dim Rs As New ADODB.Recordset
Rs.ActiveConnection = cn
Rs.CursorLocation = adUseClient
Rs.CursorType = adOpenDynamic
cn.CommandTimeout = 3600

strSQL = "RH_CTS_GENERA_TELECREDITO  '" & GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index) & "','" & GridEX1.Value(GridEX1.Columns("TIPO_PLANILLA").Index) & "','" & GridEX1.Value(GridEX1.Columns("NUM_CORRE_CTS").Index) & "','" & Me.txtCodMoneda & "','" & Opcion & "'"

Rs.Open strSQL


If Rs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Function
End If

FinTelecredito

If GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index) = "001" Then
   If GridEX1.Value(GridEX1.Columns("TIPO_PLANILLA").Index) = "E" Then
        Open "C:\CTS_Empleados_001.txt" For Output As #1
   Else
        Open "C:\CTS_Obreros_001.txt" For Output As #1
   End If
End If
If GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index) = "002" Then
   If GridEX1.Value(GridEX1.Columns("TIPO_PLANILLA").Index) = "E" Then
        Open "C:\CTS_Empleados_002.txt" For Output As #1
   Else
        Open "C:\CTS_Obreros_002.txt" For Output As #1
   End If
End If

Do While (Not Rs Is Nothing)
    If Rs.State = adStateClosed Then Exit Do
    While Not Rs.EOF
        Plin Rs!Dato
        Rs.MoveNext
    Wend
    Set Rs = Rs.NextRecordset
Loop


Close #1
Mensajes kMESSAGE_INF_PROCESS_SATISFACTO
'Unload Me

Exit Function
errx:
    Aviso err.Description, 2
    
End Function

Sub Reporte()

Dim Rs As New ADODB.Recordset
Dim oo As Object
Dim sEmpresa As String

On Error GoTo ErrorImpresion
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptTelecreditoCTS.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", "RH_CTS_GENERA_TELECREDITO  '" & GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index) & "','" & GridEX1.Value(GridEX1.Columns("TIPO_PLANILLA").Index) & "','" & GridEX1.Value(GridEX1.Columns("NUM_CORRE_CTS").Index) & "','" & Me.txtCodMoneda & "','" & "2" & "'", Me.TxtNom_Fabrica, Me.txtTipo_Des, GridEX1.Value(GridEX1.Columns("NUM_CORRE_CTS").Index), Me.txtDesMoneda, GridEX1.Value(GridEX1.Columns("Fec_Inicio_Periodo").Index), GridEX1.Value(GridEX1.Columns("Fec_Fin_Periodo").Index), GridEX1.Value(GridEX1.Columns("Fec_Emision").Index), GridEX1.Value(GridEX1.Columns("Obsevaciones").Index), cCONNECT, sEmpresa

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

Private Function FinTelecredito() As Boolean
    Close #1
            
    DeleteFileStream "C:\PAGHABEM.txt"
    DeleteFileStream "C:\PAGHABOB.txt"

End Function

Public Function DeleteFileStream(ByVal varRutaArchivo As String)
On Error Resume Next
    Dim fs As Scripting.FileSystemObject
    Set fs = New Scripting.FileSystemObject
    
    Dim File1 As Scripting.TextStream
    
    If fs.FileExists(varRutaArchivo) Then
        DeleteFile varRutaArchivo
    End If
End Function

Function TelecreditoCTS(CodBanco As String)
    Dim oPrint As LibraryVB.clsPrintFile
On Error GoTo errx
  
    Set oPrint = New clsPrintFile
    Close #1
            
    If GridEX1.Value(GridEX1.Columns("TIPO_PLANILLA").Index) = "E" Then
        Open "C:\PAGOSCTSEMP.txt" For Output As #1
    Else
        Open "C:\PAGOSCTSOBR.txt" For Output As #1
    End If
    
    IMPRIME_CAB_CTS (CodBanco)
    IMPRIME_DET_CTS (CodBanco)
    
    Close #1
    Set oPrint = Nothing
    
    MsgBox "Archivo generado correctamente...", vbInformation, "Depósito CTS"
    Exit Function
errx:
      Aviso err.Description, 3
End Function

Sub TelecreditoBBVA()
Dim sql As String
Dim sTit As String
On Error GoTo hand

    sTit = "Generar Telecredito BBVA Continental"

    If MsgBox("Desea Generar El Telecredito BBVA Continental...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    IMPRIMIR_DOCSALIDA_TELECREDITOBBVA
    
    MsgBox "Archivo generado correctamente...", vbInformation, sTit
Exit Sub
hand:
    ErrorHandler err, "Telebanking"
End Sub

Function IMPRIMIR_DOCSALIDA_TELECREDITOBBVA() As Boolean
On Error GoTo errx
Dim strSQL As String
Dim sNomPartida As String
Dim oPrint As clsPrintFile
ilin = 0
Set oPrint = New clsPrintFile
    IMPRIMIR_DOCSALIDA_TELECREDITOBBVA = False

    IMPRIME_DET_DOCSALIDA_TELECREDITOBBVA ""

    IMPRIMIR_DOCSALIDA_TELECREDITOBBVA = True
    
Exit Function
errx:
      Aviso err.Description, 3
End Function

Sub IMPRIME_DET_DOCSALIDA_TELECREDITOBBVA(sNomPartida As String)
Dim Rs As ADODB.Recordset
Dim strSQL As String
Dim strCadena As String

    Set Rs = New ADODB.Recordset
    Rs.ActiveConnection = cCONNECT
    Rs.CursorLocation = adUseClient
    Rs.CursorType = adOpenStatic
    
    strSQL = "exec rh_Genera_Archivo_Telecredito_Cts_BBVA '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tipo_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Cts").Index) & "','02'"

    Rs.Open strSQL

End Sub

Sub IMPRIME_CAB_CTS(CodBanco As String)
    Dim Rs As ADODB.Recordset
    Dim strSQL As String, strCadena As String, sFecha As String, sObservacion As String, sControl As String, sTotal As String
    Dim i As Integer
    Dim oCon As ADODB.Connection
    
    Set oCon = New ADODB.Connection
    
    oCon.CursorLocation = adUseClient
    oCon.Open cCONNECT
    oCon.CommandTimeout = 3600
    
    Set Rs = New ADODB.Recordset
    Rs.ActiveConnection = oCon 'cCONNECT
    Rs.CursorLocation = adUseClient
    Rs.CursorType = adOpenStatic

    strSQL = "rh_Genera_Archivo_Telecredito_Cts '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tipo_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Cts").Index) & "','" & CodBanco & "','1'"

    Rs.Open strSQL

    If CodBanco = "02" Then 'BBVA
        sFecha = Format(Date, "YYYYMMDD")
        sTotal = Format(Rs!MontoTotalPag, "###0.00")
        sTotal = Replace(sTotal, ".", "")
        sTotal = String(15 - Len(sTotal), "0") & sTotal
        sObservacion = GridEX1.Value(GridEX1.Columns("Obsevaciones").Index)
        
        If Rs.RecordCount Then
            Rs.MoveFirst
            For i = 1 To Rs.RecordCount
                strCadena = Rs!TipoDocEmpPag & Rs!RegistroCabecera & AlExp(Rs!NroCuentaCargo, 20) & Rs!moneda & _
                sTotal & "F" & sFecha & "D" & sObservacion & Trim(Rs!CantidadAbono) & "S" & "000000000000000000"
                
                Plin strCadena
                Rs.MoveNext
            Next
        End If
        
    ElseIf CodBanco = "06" Then 'BCP
        sFecha = Format(Date, "YYYYMMDD")
        sTotal = Format(Rs!MontoTotalPag, "###0.00")
        sTotal = String(17 - Len(sTotal), "0") & sTotal
        
        If Rs.RecordCount Then
            Rs.MoveFirst
            For i = 1 To Rs.RecordCount
                Call ObtenerTotalControl("06", Rs!NroCuentaCargo)
                sControl = String(15 - Len(Trim(CStr(TotalControl))), "0") & Trim(CStr(TotalControl))
                
                strCadena = Rs!RegistroCabecera & Trim(Rs!CantidadAbono) & sFecha & Rs!TipoCuentaCargo & Rs!moneda & _
                AlExp(Rs!NroCuentaCargo, 20) & Rs!TipoDocEmpPag & AlExp(Rs!NroDocEmpPag, 12) & sTotal & _
                AlExp(Rs!referencia, 40) & sControl
                
                Plin strCadena
                Rs.MoveNext
            Next
        End If
    End If
End Sub

Sub IMPRIME_DET_CTS(CodBanco As String)
    Dim Rs As ADODB.Recordset
    Dim strSQL As String, strCadena As String, sImporte As String, sTotal As String, sMoneda As String, sObservacion, sAño, sMes
    Dim i As Integer
    Dim oCon As ADODB.Connection

'    Set Rs = New ADODB.Recordset
'    Rs.ActiveConnection = cCONNECT
'    Rs.CursorLocation = adUseClient
'    Rs.CursorType = adOpenStatic
    
    Set oCon = New ADODB.Connection
    
    oCon.CursorLocation = adUseClient
    oCon.Open cCONNECT
    oCon.CommandTimeout = 3600
    
    Set Rs = New ADODB.Recordset
    Rs.ActiveConnection = oCon
    Rs.CursorLocation = adUseClient
    Rs.CursorType = adOpenStatic
    
    strSQL = "rh_Genera_Archivo_Telecredito_Cts '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tipo_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Cts").Index) & "','" & CodBanco & "','2'"

    Rs.Open strSQL

    If CodBanco = "02" Then 'BBVA
        If Rs.RecordCount Then
            Rs.MoveFirst
            For i = 1 To Rs.RecordCount
                sImporte = Rs!importe
                sImporte = Replace(sImporte, ".", "")
                sImporte = String(15 - Len(sImporte), "0") & sImporte
                sTotal = Rs![TOTAL SUELDOS]
                sTotal = Replace(sTotal, ".", "")
                sTotal = String(15 - Len(sTotal), "0") & sTotal
                If Rs!moneda = "S" Then sMoneda = "PEN" Else sMoneda = "USD"
                sObservacion = GridEX1.Value(GridEX1.Columns("Obsevaciones").Index)
                                
                strCadena = "002" & Rs!TIPODOCBBVA & AlExp(Rs!NRODOC, 12) & "P" & AlExp(Rs!Cod_Cuenta_Cts, 20) & AlExp(Rs!Nombre, 40) & sImporte & sObservacion & Chr(9) & Chr(9) & sTotal & AlExp(sMoneda, 21)
                
                Plin strCadena
                Rs.MoveNext
            Next
        End If
        
    ElseIf CodBanco = "06" Then 'BCP
        If Rs.RecordCount Then
            Rs.MoveFirst
            For i = 1 To Rs.RecordCount
                sImporte = Format(Rs!importe, "###0.00")
                sImporte = String(17 - Len(sImporte), "0") & sImporte
                sTotal = Format(Rs![TOTAL SUELDOS], "###0.00")
                sTotal = String(17 - Len(sTotal), "0") & sTotal
                If Rs!moneda = "S" Then sMoneda = "0001" Else sMoneda = "1001"
                
                strCadena = "2" & AlExp(Rs!Cod_Cuenta_Cts, 20) & Rs!TIPODOC & AlExp(Rs!NRODOC, 12) & Space(3) & _
                AlExp(Rs!Nombre, 75) & AlExp(Rs!REFBENEF, 40) & AlExp(Rs!REFEMP, 20) & sMoneda & sImporte & sMoneda & sTotal
                
                Plin strCadena
                Rs.MoveNext
            Next
        End If
    
    ElseIf CodBanco = "03" Then 'PICHINCHA
        If Rs.RecordCount Then
            Rs.MoveFirst
            For i = 1 To Rs.RecordCount
                sImporte = Rs!importe * 100
                sTotal = Rs![TOTAL SUELDOS] * 100
                
                If Rs!moneda = "S" Then sMoneda = "PEN" Else sMoneda = "USD"
                sObservacion = GridEX1.Value(GridEX1.Columns("Obsevaciones").Index)
                sAño = Year(GridEX1.Value(GridEX1.Columns("Fec_Emision").Index))
                sMes = String(2 - Len(Month(GridEX1.Value(GridEX1.Columns("Fec_Emision").Index))), "0") & Month(GridEX1.Value(GridEX1.Columns("Fec_Emision").Index))
                
                strCadena = "PA" & Chr(9) & "894475509" & Chr(9) & CStr(i) & Chr(9) & Chr(9) & CStr(Rs!NRODOC) & Chr(9) & sMoneda & Chr(9) & _
                CStr(sImporte) & Chr(9) & "CRE" & Chr(9) & "35" & Chr(9) & "CTS" & Chr(9) & CStr(Rs!Cod_Cuenta_Cts) & Chr(9) & "C" & Chr(9) & _
                CStr(Rs!NRODOC) & Chr(9) & Trim(Rs!Nombre) & Chr(9) & Chr(9) & Chr(9) & Chr(9) & Chr(9) & CStr(AlExp(sObservacion, 40)) & Chr(9) & "CTS" & Chr(9) & sMes & Chr(9) & sAño & Chr(9) & sMoneda & Chr(9) & sTotal
                
                Plin strCadena
                Rs.MoveNext
            Next
        End If
    End If
End Sub

Sub ObtenerTotalControl(CodBanco As String, NroCuentaCargo As String)
    Dim Rs As ADODB.Recordset
    Dim strSQL As String
    Dim i As Integer
    Dim TotalAbonos  As Double
    Dim TotalCargo As Double
    
    TotalCargo = CDbl(Mid(NroCuentaCargo, 4, Len(NroCuentaCargo) - 3))
    
    Set Rs = New ADODB.Recordset
    Rs.ActiveConnection = cCONNECT
    Rs.CursorLocation = adUseClient
    Rs.CursorType = adOpenStatic

    strSQL = "rh_Genera_Archivo_Telecredito_Cts '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tipo_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Cts").Index) & "','" & CodBanco & "','2'"

    Rs.Open strSQL
    
    If Rs.RecordCount Then
        Rs.MoveFirst
        For i = 1 To Rs.RecordCount
            TotalAbonos = TotalAbonos + CDbl(Mid(Rs!Cod_Cuenta_Cts, 4, Len(Rs!Cod_Cuenta_Cts) - 3))
            Rs.MoveNext
        Next
    End If
    
    TotalControl = TotalCargo + TotalAbonos
End Sub

Sub TelecreditoINTERBANK()
Dim sql As String
Dim sTit As String
On Error GoTo hand

    sTit = "Generar Telecredito Interbank"

    If MsgBox("Desea Generar El Telecredito Interbank...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    IMPRIMIR_DOCSALIDA_TELECREDITOINTERBANK
    
    MsgBox "Archivo generado correctamente...", vbInformation, sTit
Exit Sub
hand:
    ErrorHandler err, "Telebanking"
End Sub

Function IMPRIMIR_DOCSALIDA_TELECREDITOINTERBANK() As Boolean
On Error GoTo errx
Dim strSQL As String
Dim sNomPartida As String

    IMPRIMIR_DOCSALIDA_TELECREDITOINTERBANK = False

    IMPRIME_DET_DOCSALIDA_TELECREDITOINTERBANK ""

    IMPRIMIR_DOCSALIDA_TELECREDITOINTERBANK = True
    
Exit Function
errx:
      Aviso err.Description, 3
End Function

Sub IMPRIME_DET_DOCSALIDA_TELECREDITOINTERBANK(sNomPartida As String)
Dim Rs As ADODB.Recordset
Dim strSQL As String
Dim strCadena As String

    Set Rs = New ADODB.Recordset
    Rs.ActiveConnection = cCONNECT
    Rs.CursorLocation = adUseClient
    Rs.CursorType = adOpenStatic
    
    strSQL = "exec rh_Genera_Archivo_Telecredito_Cts_INTERBANK '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tipo_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Cts").Index) & "','04'"

    Rs.Open strSQL
End Sub


