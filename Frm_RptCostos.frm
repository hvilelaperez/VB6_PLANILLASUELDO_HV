VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_RptCostos 
   Caption         =   "Totales por Centro De Costo"
   ClientHeight    =   8085
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12540
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   8085
   ScaleWidth      =   12540
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pctHorizontalDetallado 
      BackColor       =   &H00C0C0C0&
      Height          =   1725
      Left            =   5010
      ScaleHeight     =   1665
      ScaleWidth      =   2655
      TabIndex        =   31
      Top             =   4950
      Visible         =   0   'False
      Width           =   2715
      Begin VB.OptionButton opt921929 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Centro 921 - 929"
         Height          =   225
         Left            =   270
         TabIndex        =   33
         Top             =   540
         Width           =   1995
      End
      Begin VB.OptionButton opt901909 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Centro 901 - 909"
         Height          =   225
         Left            =   270
         TabIndex        =   32
         Top             =   210
         Value           =   -1  'True
         Width           =   1995
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   90
         TabIndex        =   34
         Top             =   990
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_RptCostos.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame3 
      Height          =   5385
      Left            =   11040
      TabIndex        =   10
      Top             =   2520
      Width           =   1452
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   5130
         Left            =   60
         TabIndex        =   11
         Top             =   150
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   9049
         Custom          =   $"Frm_RptCostos.frx":0097
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1250
         ControlHeigth   =   620
         ControlSeparator=   20
      End
   End
   Begin VB.Frame Frame2 
      Height          =   5415
      Left            =   0
      TabIndex        =   8
      Top             =   2520
      Width           =   11055
      Begin GridEX20.GridEX GridEX1 
         Height          =   5175
         Left            =   30
         TabIndex        =   9
         Top             =   120
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   9128
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_RptCostos.frx":036B
         Column(2)       =   "Frm_RptCostos.frx":0433
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_RptCostos.frx":04D7
         FormatStyle(2)  =   "Frm_RptCostos.frx":060F
         FormatStyle(3)  =   "Frm_RptCostos.frx":06BF
         FormatStyle(4)  =   "Frm_RptCostos.frx":0773
         FormatStyle(5)  =   "Frm_RptCostos.frx":084B
         FormatStyle(6)  =   "Frm_RptCostos.frx":0903
         ImageCount      =   0
         PrinterProperties=   "Frm_RptCostos.frx":09E3
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2532
      Left            =   15
      TabIndex        =   4
      Top             =   -30
      Width           =   12492
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1560
         TabIndex        =   36
         Top             =   500
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2280
         TabIndex        =   35
         Top             =   500
         Width           =   1575
      End
      Begin VB.TextBox txtCodClasePlanilla 
         Height          =   288
         Left            =   1560
         TabIndex        =   30
         Top             =   1760
         Width           =   612
      End
      Begin VB.TextBox txtDesClasePlanilla 
         Height          =   288
         Left            =   2160
         TabIndex        =   29
         Top             =   1760
         Width           =   3252
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   0
         Top             =   200
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2280
         TabIndex        =   1
         Top             =   200
         Width           =   3705
      End
      Begin VB.CheckBox chk_Grati 
         Caption         =   "Gratificacion"
         Height          =   255
         Left            =   6120
         TabIndex        =   7
         Top             =   2160
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox Txt_Descripcion 
         Height          =   285
         Left            =   2760
         TabIndex        =   3
         Top             =   2160
         Width           =   3135
      End
      Begin VB.TextBox Txt_Codigo 
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Top             =   2160
         Width           =   1215
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   612
         Left            =   11040
         TabIndex        =   5
         Top             =   600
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
      Begin VB.Frame fraSemana 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   948
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Visible         =   0   'False
         Width           =   9612
         Begin VB.OptionButton optMensual 
            Caption         =   "Mensual"
            Height          =   252
            Left            =   1440
            TabIndex        =   18
            Top             =   120
            Width           =   1092
         End
         Begin VB.OptionButton optSemanal 
            Caption         =   "Semanal"
            Height          =   252
            Left            =   120
            TabIndex        =   17
            Top             =   120
            Width           =   1332
         End
         Begin VB.Frame fraMensual 
            Height          =   492
            Left            =   120
            TabIndex        =   25
            Top             =   360
            Width           =   7212
            Begin MSComCtl2.DTPicker dtpMensual 
               Height          =   288
               Left            =   1320
               TabIndex        =   26
               Top             =   120
               Width           =   1248
               _ExtentX        =   2196
               _ExtentY        =   503
               _Version        =   393216
               CustomFormat    =   "MMM yyyy"
               Format          =   95551491
               CurrentDate     =   38983
            End
            Begin VB.Label Label5 
               Caption         =   "Año-Mes"
               Height          =   252
               Left            =   240
               TabIndex        =   27
               Top             =   156
               Width           =   732
            End
         End
         Begin VB.Frame fraSemanal 
            Height          =   492
            Left            =   100
            TabIndex        =   19
            Top             =   360
            Width           =   7812
            Begin VB.TextBox txtAnhioSem 
               Height          =   285
               Left            =   1340
               TabIndex        =   21
               Top             =   140
               Width           =   690
            End
            Begin VB.TextBox txtSemana 
               Height          =   300
               Left            =   3120
               TabIndex        =   20
               Top             =   140
               Width           =   492
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "Año:"
               Height          =   192
               Left            =   120
               TabIndex        =   24
               Top             =   168
               Width           =   336
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Semana :"
               Height          =   192
               Left            =   2280
               TabIndex        =   23
               Top             =   170
               Width           =   672
            End
            Begin VB.Label lblFecha 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               ForeColor       =   &H80000008&
               Height          =   240
               Left            =   3840
               TabIndex        =   22
               Top             =   180
               Width           =   3228
            End
         End
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   612
         Left            =   120
         TabIndex        =   14
         Top             =   960
         Width           =   7212
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   288
            Left            =   1440
            TabIndex        =   15
            Top             =   204
            Width           =   1248
            _ExtentX        =   2196
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   95551491
            CurrentDate     =   38983
         End
         Begin VB.Label Label2 
            Caption         =   "Año-Mes"
            Height          =   252
            Left            =   120
            TabIndex        =   16
            Top             =   240
            Width           =   732
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   240
         TabIndex        =   37
         Top             =   500
         Width           =   975
      End
      Begin VB.Label Label6 
         Caption         =   "Clase Planilla : "
         Height          =   252
         Left            =   240
         TabIndex        =   28
         Top             =   1800
         Width           =   1092
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   200
         Width           =   570
      End
      Begin VB.Label Label3 
         Caption         =   "Centro De Costo"
         Height          =   252
         Left            =   240
         TabIndex        =   6
         Top             =   2160
         Width           =   1212
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RptCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public snumcorre As String
Public strSQL As String
Public Strsql_Agrupado As String
Public sreg As Integer
Public sgrati As String

'Dim CTRL_1 As Boolean
'Dim CTRL_2 As Boolean
Dim temp As Integer
'Dim cmdejecutar_Click As Frm_Toolbar
'Private frmParent As Form

Private Sub chk_Grati_Click()
If chk_Grati.Value = 0 Then
    sgrati = "N"
End If
If chk_Grati.Value = 1 Then
sgrati = "S"
End If
End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    txtCodClasePlanilla.SetFocus
End If
End Sub

Private Sub dtpMensual_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        txtCodClasePlanilla.SetFocus
    End If
End Sub


Private Sub Form_Load()

Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'cmdejecutar.SetFocus
FunctButt2.FunctionsUser = sSeguridad

sgrati = "N"
dtpAnoMes.Value = Date
optSemanal.Value = True
dtpMensual.Value = Date
End Sub

'Private Sub Form_Activate()
'Dim iTemp As Integer
'iTemp = 1
'Frm_Toolbar.CambiarContenedor iTemp, Me
'
'End Sub
'
'
'Private Sub Form_Unload(Cancel As Integer)
'Dim iTemp As Integer
'    iTemp = 2
'    Frm_Toolbar.CambiarContenedor iTemp, Me
'End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
mostrar
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand


Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "AGRUPADO"
        AGRUPADO
    Case "AGRUPADOH"
        AGRUPADOH
    Case "AGRUPADOHDET"
        pctHorizontalDetallado.Visible = True
    Case "DETALLE"
        If GridEX1.RowCount = 0 Then Exit Sub
        Frm_ShowDetalle.sTipo = Txt_Tipo
        Frm_ShowDetalle.nomFabrica = Me.TxtNom_Fabrica
        Frm_ShowDetalle.grati = sgrati
        Frm_ShowDetalle.snum_corre = GridEX1.Value(GridEX1.Columns("Num_corre").Index)
        Frm_ShowDetalle.sTip_Concepto = GridEX1.Value(GridEX1.Columns("Tip_Concepto").Index)
        Frm_ShowDetalle.sCod_Concepto = Mid(GridEX1.Value(GridEX1.Columns("Concepto").Index), 2, 2)
        Frm_ShowDetalle.Ano = GridEX1.Value(GridEX1.Columns("ANo").Index)
        Frm_ShowDetalle.Mes = GridEX1.Value(GridEX1.Columns("MES").Index)
        Frm_ShowDetalle.semana = GridEX1.Value(GridEX1.Columns("semana").Index)
         Frm_ShowDetalle.sEmpresa = Trim(Txtcod_Fabrica.Text)
        Frm_ShowDetalle.sCod_Clase_Planilla = Trim(txtCodClasePlanilla.Text)
        Frm_ShowDetalle.mostrar
        Frm_ShowDetalle.Caption = "Concepto :" & GridEX1.Value(GridEX1.Columns("Concepto").Index)
        Frm_ShowDetalle.Show 1
    Case "VOUCHER"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_Voucher_Contable.grati = sgrati
            Frm_Voucher_Contable.sTipo = Txt_Tipo
            Frm_Voucher_Contable.snum_corre = GridEX1.Value(GridEX1.Columns("Num_corre").Index)
            Frm_Voucher_Contable.Ano = GridEX1.Value(GridEX1.Columns("ANo").Index)
            Frm_Voucher_Contable.Mes = GridEX1.Value(GridEX1.Columns("MES").Index)
               Frm_Voucher_Contable.sEmpresa = Trim(Txtcod_Fabrica.Text)
               Frm_Voucher_Contable.cod_clase_planilla = Trim(txtCodClasePlanilla.Text)
            Frm_Voucher_Contable.Voucher_Contable
            Frm_Voucher_Contable.Show 1
    Case "DBF"
    
       
        
                If GridEX1.RowCount = 0 Then Exit Sub
                 If Txt_Tipo = "E" Then
                    snumcorre = "0000" & GridEX1.Value(GridEX1.Columns("ANo").Index) & GridEX1.Value(GridEX1.Columns("MES").Index) & "51"
                End If
                If Txt_Tipo = "O" Then
                    snumcorre = "0000" & GridEX1.Value(GridEX1.Columns("ANo").Index) & GridEX1.Value(GridEX1.Columns("MES").Index) & "52"
                End If
                
                
                strSQL = "SELECT isnull(count(*),0) FROM  CN_COMMMESANO WHERE NUM_CORRE = '" & snumcorre & "'"
                       
                sreg = Trim(DevuelveCampo(strSQL, cCONNECT))
                
                If sreg <> 0 Then
                    MsgBox "Ya se Genero El Asiento"
                    Exit Sub
                End If
                strSQL = "RH_GENERA_VOUCHER_CONTABLE '" & GridEX1.Value(GridEX1.Columns("ANo").Index) & "','" & GridEX1.Value(GridEX1.Columns("MES").Index) & "','" & Txt_Tipo.Text & "','S','" & vusu & "','" & Trim(Txtcod_Fabrica.Text) & "','" & sgrati & "','" & Trim(txtCodClasePlanilla.Text) & "'"
                'strSQL = "RH_GENERA_VOUCHER_CONTABLE '" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_corre").Index) & "','S','" & vusu & "','" & Trim(Txtcod_Fabrica.Text) & "'"
                Call ExecuteSQL(cCONNECT, strSQL)
                
        '        If Txt_Tipo = "E" Then
        '            snumcorre = "51" & GridEX1.Value(GridEX1.Columns("Año").Index) & GridEX1.Value(GridEX1.Columns("MES").Index) & IIf(chk_Grati.Value = "1", "0002", "0001")
        '            Graba_Dbf "Genera_dbf_planilla  '" & snumcorre & "'"
        '        End If
        '        If Txt_Tipo = "O" Then
        '            snumcorre = "52" & GridEX1.Value(GridEX1.Columns("Año").Index) & GridEX1.Value(GridEX1.Columns("MES").Index) & IIf(chk_Grati.Value = "1", "0002", "0001")
        '            Graba_Dbf "Genera_dbf_planilla  '" & snumcorre & "'"
        '
        '        End If
                MsgBox "La Transferencia se Realizo con Exito"
    Case "SALIR"
        Unload Me

End Select

Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"

End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        AGRUPADOHDET
    Case "CANCELAR"
        pctHorizontalDetallado.Visible = False
End Select
End Sub

Private Sub optMensual_Click()
    Me.fraSemanal.Visible = False
    Me.fraMensual.Visible = True
    Me.txtAnhioSem = ""
    Me.txtSemana = ""
End Sub

Private Sub optSemanal_Click()
    Me.fraMensual.Visible = False
    Me.fraSemanal.Visible = True
End Sub



Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_CCOSTO(1)
        Else
            Call Me.BUSCA_CCOSTO(3)
        End If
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

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        Txt_Tipo.Text = UCase(Txt_Tipo.Text)
        If Txtcod_Fabrica = "001" And (Txt_Tipo = "O" Or Txt_Tipo = "o") Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
            Me.optSemanal.Value = True
            txtAnhioSem.SetFocus
        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
            dtpAnoMes.SetFocus
        End If
        
        
    End If
End Sub
Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and Cod_Fabrica='001'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Descripcion.Text) & "% ' and Cod_Fabrica='001' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla Where  Cod_Fabrica='001' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Sub BUSCA_CCOSTO(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oPARENT = Me
    If Tipo = "1" Then
        oTipo.sQuery = "Rh_muestra_CentroCosto_Ano_Mes '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "'"
    Else
         oTipo.sQuery = "Rh_muestra_CentroCosto_Ano_Mes '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "'"
    End If
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        Me.Txt_Codigo = Trim(Codigo)
        Me.Txt_Descripcion = Trim(Descripcion)
        Codigo = ""
        Descripcion = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
Dim SMES As String
Dim SANO As String
Dim ssemana As String

If Txt_Tipo = "O" And Txtcod_Fabrica = "001" Then
    If Me.optSemanal Then
        SANO = txtAnhioSem
        SMES = ""
        ssemana = txtSemana
    Else
        SANO = Format(dtpMensual, "yyyy")
        SMES = Format(dtpMensual, "mm")
    End If
Else
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    ssemana = ""
End If

    strSQL = "Rh_Muestra_Totales_Centro_CostoXX '" & _
              Txtcod_Fabrica & "','" & _
              SANO & "','" & _
              SMES & "','" & _
              Txt_Tipo & "','" & _
              Txt_Codigo & "','" & _
              txtCodClasePlanilla & "','" & _
              ssemana & "','" & _
              vusu & "'"
    
    Strsql_Agrupado = "Rh_Muestra_Totales_Centro_Costo_Agrupado '" & Txtcod_Fabrica & "','" & SANO & "','" & SMES & "','" & Txt_Tipo & "','" & Txt_Codigo & "','" & sgrati & "','" & ssemana & "','" & vusu & "','" & txtCodClasePlanilla.Text & "'"
    
   ' Strsql = "Rh_Muestra_Totales_Centro_Costo_sufijo '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & Txt_Tipo & "','" & Txt_Codigo & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'    GridEX1.FrozenColumns = 6
      
    GridEX1.Columns("Concepto").Width = 3100
    GridEX1.Columns("Concepto").Caption = "Concepto"
    GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Cod_CenCost").Width = 0
    GridEX1.Columns("Tip_Concepto").Width = 0
    
    GridEX1.Columns("Cod_CenCost").Width = 0
    GridEX1.Columns("Totales").Width = 0
    
    GridEX1.Columns("Concepto").HeaderAlignment = jgexAlignCenter
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sEmpresa As String

    Set oo = CreateObject("excel.application")
    
    If Txtcod_Fabrica = "002" Then
        sEmpresa = DevuelveCampo("SELECT DES_COMP_EMP FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
        oo.Workbooks.Open App.Path & "\Rpt_Costos_Planilla.XLT"
    End If
    If Txtcod_Fabrica = "001" Then
        sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
        oo.Workbooks.Open App.Path & "\Rpt_Costos_Planilla_Cotton.XLT"
    End If
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, cCONNECT, sEmpresa
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    txtSemana.SetFocus
End If
End Sub




Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        Txt_Tipo.SetFocus
    End If
End If

End Sub
Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub



Private Sub txtCodClasePlanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodClasePlanilla.Text) = "" Then
            Call Me.BuscaClasePlanilla(3)
        Else
            Call Me.BuscaClasePlanilla(1)
        End If
    End If
End Sub

Private Sub txtDesClasePlanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDesClasePlanilla.Text) = "" Then
        Call Me.BuscaClasePlanilla(3)
      Else
         Call Me.BuscaClasePlanilla(2)
      End If
    End If
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub


Sub AGRUPADO()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim rs As New ADODB.Recordset
Dim sEmpresa As String

    sEmpresa = DevuelveCampo("SELECT DES_COMP_EMP FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open App.Path & "\Rpt_Costos_Planilla.XLT"
    
    Set rs = GetRecordset(cCONNECT, Strsql_Agrupado)
           
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", rs, cCONNECT, sEmpresa
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub AGRUPADOH()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim rs As New ADODB.Recordset
Dim stitu As String
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open App.Path & "\Rpt_Costos_Planilla_Horizontal.XLT"
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    If UCase(Txt_Tipo.Text) = "O" Then
        stitu = "*** PLANILLA DE SALARIOS POR CENTRO DE COSTO ***"
    Else
        stitu = "*** PLANILLA DE SUELDOS POR CENTRO DE COSTO ***"
    End If
    
    Set rs = GetRecordset(cCONNECT, Strsql_Agrupado + ", '2' ")
           
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", rs, cCONNECT, stitu, sRutaLogo
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub AGRUPADOHDET()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim rs As New ADODB.Recordset
Dim stitu As String

    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open App.Path & "\Rpt_Costos_Planilla_Horizontal.XLT"
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    If UCase(Txt_Tipo.Text) = "O" Then
        stitu = "*** PLANILLA DE SALARIOS POR CENTRO DE COSTO ***"
    Else
        stitu = "*** PLANILLA DE SUELDOS POR CENTRO DE COSTO ***"
    End If
    
    Set rs = GetRecordset(cCONNECT, Strsql_Agrupado + ", '2' ")
    
    Set rs = GetRecordset(cCONNECT, Strsql_Agrupado + ", '3' " + IIf(opt901909.Value, ",'1'", ",'2'"))
    
           
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", rs, cCONNECT, stitu, sRutaLogo
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub


Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Me.FunctButt1.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtSemana.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        Me.FunctButt1.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
        Case 4
        
    End Select
   'AVANZA 13
End Sub

Public Sub BuscaClasePlanilla(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_Clase_Planilla) as 'Codigo' , RTRIM(Descripcion_Clase_Planilla) AS 'Descripción' FROM rh_clases_planilla WHERE  cod_clase_planilla not in ('10','11','12') and "
    Me.txtCodClasePlanilla = Trim(txtCodClasePlanilla)
    Me.txtDesClasePlanilla = Trim(txtDesClasePlanilla)
    sField = txtCod_Modulo
    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_Clase_Planilla   like '%" & Trim(txtCodClasePlanilla.Text) & "%'  "
    Case 2: strSQL = strSQL & " Descripcion_Clase_Planilla  like '%" & Trim(txtDesClasePlanilla.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Clase_Planilla) as 'Codigo' , RTRIM(Descripcion_Clase_Planilla) AS 'Descripción' FROM rh_clases_planilla   where cod_clase_planilla not in ('10','11','12')"
    End Select
    
    
    txtCodClasePlanilla = ""
    txtDesClasePlanilla = ""
    With frmBusqGeneral
        Set .oPARENT = Me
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
            txtCodClasePlanilla = RTrim(Codigo)
            txtDesClasePlanilla = RTrim(Descripcion)
            FunctButt1.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
