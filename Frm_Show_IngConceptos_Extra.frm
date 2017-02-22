VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Show_IngConceptos_Extra 
   Caption         =   "Ingreso de Conceptos"
   ClientHeight    =   9465
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12705
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9465
   ScaleWidth      =   12705
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   8685
      Left            =   30
      TabIndex        =   4
      Top             =   0
      Width           =   12615
      Begin VB.Frame Frame2 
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
         Height          =   975
         Left            =   120
         TabIndex        =   37
         Top             =   120
         Width           =   12375
         Begin VB.TextBox Txt_Desconcepto 
            Height          =   300
            Left            =   1800
            TabIndex        =   41
            Top             =   580
            Width           =   2175
         End
         Begin VB.TextBox Txt_Concepto 
            Height          =   300
            Left            =   1320
            TabIndex        =   40
            Top             =   580
            Width           =   495
         End
         Begin VB.TextBox Txt_Des_Tipo 
            Height          =   300
            Left            =   1800
            TabIndex        =   39
            Top             =   220
            Width           =   2175
         End
         Begin VB.TextBox Txt_Tipo_Concepto 
            Height          =   300
            Left            =   1320
            TabIndex        =   0
            Top             =   220
            Width           =   495
         End
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   495
            Left            =   11040
            TabIndex        =   38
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
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Concepto :"
            Height          =   195
            Left            =   120
            TabIndex        =   43
            Top             =   580
            Width           =   780
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Concepto :"
            Height          =   195
            Left            =   120
            TabIndex        =   42
            Top             =   220
            Width           =   1140
         End
      End
      Begin VB.Frame Frame3 
         Height          =   5955
         Left            =   120
         TabIndex        =   25
         Top             =   2640
         Width           =   12375
         Begin VB.Frame Fra_Ingreso_Conceptos 
            Caption         =   "Adicionar Conceptos"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   2535
            Left            =   2040
            TabIndex        =   26
            Top             =   2910
            Visible         =   0   'False
            Width           =   7335
            Begin VB.TextBox Txt_Codigo 
               Height          =   285
               Left            =   1920
               MaxLength       =   4
               TabIndex        =   30
               Top             =   360
               Width           =   1095
            End
            Begin VB.TextBox Txt_Importe 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1920
               TabIndex        =   29
               Text            =   "0"
               Top             =   720
               Width           =   1095
            End
            Begin VB.TextBox Txt_Periodo1 
               Height          =   285
               Left            =   1920
               MaxLength       =   4
               TabIndex        =   28
               Top             =   1080
               Visible         =   0   'False
               Width           =   615
            End
            Begin VB.TextBox txtGlosam 
               Height          =   285
               Left            =   1320
               TabIndex        =   27
               Top             =   1440
               Width           =   5895
            End
            Begin FunctionsButtons.FunctButt FunctButt3 
               Height          =   510
               Left            =   2400
               TabIndex        =   31
               Top             =   1920
               Width           =   2460
               _ExtentX        =   4339
               _ExtentY        =   900
               Custom          =   $"Frm_Show_IngConceptos_Extra.frx":0000
               Orientacion     =   0
               Style           =   0
               Language        =   0
               TypeImageList   =   0
               ControlWidth    =   1155
               ControlHeigth   =   490
               ControlSeparator=   110
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "Codigo Trabajador  :"
               Height          =   195
               Left            =   240
               TabIndex        =   35
               Top             =   360
               Width           =   1440
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Importe   :"
               Height          =   195
               Left            =   240
               TabIndex        =   34
               Top             =   720
               Width           =   705
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Periodo    :"
               Height          =   195
               Left            =   240
               TabIndex        =   33
               Top             =   1080
               Visible         =   0   'False
               Width           =   765
            End
            Begin VB.Label Label13 
               Caption         =   "Glosa :"
               Height          =   255
               Left            =   240
               TabIndex        =   32
               Top             =   1440
               Width           =   735
            End
         End
         Begin GridEX20.GridEX GridEX1 
            Height          =   5775
            Left            =   120
            TabIndex        =   36
            Top             =   120
            Width           =   12135
            _ExtentX        =   21405
            _ExtentY        =   10186
            Version         =   "2.0"
            AutomaticSort   =   -1  'True
            RecordNavigator =   -1  'True
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "Frm_Show_IngConceptos_Extra.frx":0093
            Column(2)       =   "Frm_Show_IngConceptos_Extra.frx":015B
            FormatStylesCount=   6
            FormatStyle(1)  =   "Frm_Show_IngConceptos_Extra.frx":01FF
            FormatStyle(2)  =   "Frm_Show_IngConceptos_Extra.frx":0337
            FormatStyle(3)  =   "Frm_Show_IngConceptos_Extra.frx":03E7
            FormatStyle(4)  =   "Frm_Show_IngConceptos_Extra.frx":049B
            FormatStyle(5)  =   "Frm_Show_IngConceptos_Extra.frx":0573
            FormatStyle(6)  =   "Frm_Show_IngConceptos_Extra.frx":062B
            ImageCount      =   0
            PrinterProperties=   "Frm_Show_IngConceptos_Extra.frx":070B
         End
      End
      Begin VB.Frame frm_Grabar 
         Enabled         =   0   'False
         Height          =   1335
         Left            =   120
         TabIndex        =   6
         Top             =   1080
         Width           =   12375
         Begin VB.TextBox Txt_Periodo 
            Height          =   285
            Left            =   8160
            MaxLength       =   4
            TabIndex        =   20
            Top             =   225
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox Txt_Tareo 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   6360
            TabIndex        =   19
            Text            =   "0"
            Top             =   220
            Width           =   735
         End
         Begin VB.CommandButton Cmd_Grabar 
            Caption         =   "Adicionar"
            Height          =   375
            Left            =   11160
            TabIndex        =   18
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2595
            TabIndex        =   17
            Top             =   220
            Width           =   2985
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1755
            MaxLength       =   4
            TabIndex        =   16
            Top             =   220
            Width           =   780
         End
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1320
            MaxLength       =   1
            TabIndex        =   15
            Top             =   220
            Width           =   420
         End
         Begin VB.TextBox txtGlosa 
            Height          =   285
            Left            =   6360
            TabIndex        =   14
            Top             =   720
            Width           =   4815
         End
         Begin VB.Frame Fra_Vacaciones 
            Caption         =   "Vacaciones"
            Height          =   735
            Left            =   120
            TabIndex        =   7
            Top             =   480
            Visible         =   0   'False
            Width           =   5535
            Begin VB.TextBox Txt_Dias 
               Enabled         =   0   'False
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
               Left            =   3840
               TabIndex        =   8
               Top             =   360
               Width           =   615
            End
            Begin MSComCtl2.DTPicker DTPicker1 
               Height          =   285
               Left            =   960
               TabIndex        =   9
               Top             =   360
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   503
               _Version        =   393216
               Format          =   107282433
               CurrentDate     =   40634
            End
            Begin MSComCtl2.DTPicker DTPicker2 
               Height          =   285
               Left            =   2400
               TabIndex        =   10
               Top             =   360
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   503
               _Version        =   393216
               Format          =   107282433
               CurrentDate     =   40634
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               Caption         =   "Hasta"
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
               Left            =   2640
               TabIndex        =   13
               Top             =   120
               Width           =   510
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               Caption         =   "Desde"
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
               Left            =   1440
               TabIndex        =   12
               Top             =   120
               Width           =   555
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   "Dias"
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
               Left            =   3960
               TabIndex        =   11
               Top             =   120
               Width           =   390
            End
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Periodo"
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
            Left            =   7200
            TabIndex        =   24
            Top             =   225
            Visible         =   0   'False
            Width           =   660
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Importe"
            Height          =   195
            Left            =   5760
            TabIndex        =   23
            Top             =   225
            Width           =   525
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   120
            TabIndex        =   22
            Top             =   220
            Width           =   810
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Glosa :"
            Height          =   195
            Left            =   5760
            TabIndex        =   21
            Top             =   735
            Width           =   495
         End
      End
      Begin VB.CheckBox chkTodas 
         Caption         =   "Selecionar Todas"
         Height          =   315
         Left            =   10560
         TabIndex        =   5
         Top             =   2400
         Width           =   1785
      End
   End
   Begin VB.TextBox Txt_Monto 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   10250
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   360
      Left            =   11190
      TabIndex        =   2
      Top             =   8760
      Width           =   1335
   End
   Begin FunctionsButtons.FunctButt FunctButt5 
      Height          =   630
      Left            =   750
      TabIndex        =   1
      Top             =   9840
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   1111
      Custom          =   "0~0~CARGAINCFIJO~Verdadero~Verdadero~&Carga Incentivos Fijos~0~0~1~~0~Falso~Falso~&Carga Incentivos Fijos~"
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1350
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   1920
      TabIndex        =   3
      Top             =   8760
      Width           =   7080
      _ExtentX        =   12488
      _ExtentY        =   1111
      Custom          =   $"Frm_Show_IngConceptos_Extra.frx":08E3
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1350
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Total Concepto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   240
      Left            =   30
      TabIndex        =   46
      Top             =   0
      Width           =   1605
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Total Concepto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   240
      Left            =   30
      TabIndex        =   45
      Top             =   0
      Width           =   1605
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   10350
      TabIndex        =   44
      Top             =   8760
      Width           =   675
   End
End
Attribute VB_Name = "Frm_Show_IngConceptos_Extra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo As String
Public Descripcion As String
Public STIPO As String
Public Saccion As String
Public Snum_corre_planilla As String
Public sAno As String
Public sMes As String
Dim strSQL As String
Public Vok As Boolean
Public scod_fabrica As String
Public SanoSemana As String
Public TipoAdd As String
Public Flg_VacPagParc As String
Public simporte_vacaciones As Double
Public strSQL1 As String
Public RsVacaciones As New ADODB.Recordset
Public modo As String

Private Sub chkTodas_Click()

If GridEX1.RowCount > 0 Then
Call selTodas
Call configuragrilla
End If

End Sub

Private Sub selTodas()
    On Error GoTo SALTO_ERROR
    
    Dim oRs As New Recordset
    Dim blSW As Boolean
    
    Me.GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    oRs.MoveFirst
    Do While Not oRs.EOF
        oRs.Fields("SEL").Value = CBool(chkTodas.Value)
        oRs.MoveNext
    Loop
    
    Set GridEX1.ADORecordset = oRs
    
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
If Saccion <> "U" Or Saccion <> "I" Then
GridEX1.col = 1
End If
End Sub

Private Function conceptosSelc() As String
 Dim sCodigo  As String
 Dim sDescripcion  As String
 
 Dim oRs As New ADODB.Recordset
    GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("SEL").Value) = True Then
                sCodigo = sCodigo + "," + Right(Trim(oRs.Fields("Codigo").Value), 4)
        End If
        oRs.MoveNext
    Loop
    conceptosSelc = sCodigo
    
End Function

Private Sub Cmd_Grabar_Click()

    If Flg_VacPagParc = "S" And Me.Txt_Tipo_Concepto.Text = "1" And Me.Txt_Concepto.Text = "23" Then
'        If Me.Txt_Periodo.Text = "" Then MsgBox "Falta el Periodo": Me.Txt_Periodo.SetFocus: Exit Sub
'        If Me.Txt_Periodo.Visible = False Then MsgBox "Seleccione Adicionar ": Me.FunctButt1.SetFocus: Exit Sub
'
'            Call Vacaciones
'            Txt_Dias.Text = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
'            Grabar
'            TxtCod_Trabajador = ""
'            TxtNom_Trabajador = ""
    Else
            Grabar
            TxtCod_Trabajador = ""
            TxtNom_Trabajador = ""
            txtGlosa = ""
            Txt_Tareo = 0
            TxtCod_Trabajador.SetFocus
            Txt_Dias = 0
    End If
End Sub

Sub Vacaciones()

On Error GoTo Fin

   strSQL = "Rh_Calcula_Vacaciones '" & scod_fabrica & "','" & Me.TxtTip_Trabajador & "','" & Me.TxtCod_Trabajador & "','" & Snum_corre_planilla & "','" & Txt_Dias & "'"
  
   simporte_vacaciones = DevuelveCampo(strSQL, cCONNECT)
    
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Function Grabar_Vacaciones() As Boolean
Dim sRows As Integer
On Error GoTo hand

If Saccion = "I" Then
Txt_Importe = Txt_Tareo
Txt_Codigo = TxtCod_Trabajador

End If
If Saccion = "U" Then
    Txt_Periodo = Txt_Periodo1
    Me.txtGlosa = Me.txtGlosam
End If

strSQL = "EXEC Rh_Up_Adicionar_Conceptos_Planilla '" & Saccion & "','" & STIPO & "','" & Snum_corre_planilla & _
"','" & scod_fabrica & "','" & STIPO & "','" & Txt_Codigo & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & Replace(txt_apagar, ",", "") & "','" & sAno & "','" & sMes & "','" & vusu & "','" & ComputerName & "','" & Txt_Periodo & "','" & Me.txtGlosa & "','" & txt_diasapagar & "','" & Replace(txt_imptot, ",", "") & "'"
        
Call ExecuteSQL(cCONNECT, strSQL)
Txt_Periodo = ""
Txt_Periodo1 = ""
mostrar

          
Exit Function
hand:
    ErrorHandler err, "Sistema De Planillas"
End Function


Private Sub DTPicker1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
           SendKeys "{TAB}"
    End If
End Sub

Private Sub DTPicker2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Txt_Dias.Text = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
    End If
End Sub

Private Sub DTPicker2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Txt_Dias = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
        SendKeys "{TAB}"
    End If
End Sub

Private Sub DTPicker2_LostFocus()
    Txt_Dias = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
End Sub

Private Sub Form_Load()
Vok = False
TxtTip_Trabajador = STIPO
DTPicker1 = Now
DTPicker2 = Now
Me.chkTodas.Value = False
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ADICIONAR"
        Saccion = "I"
        frm_Grabar.Enabled = True
             
        Me.Cmd_Grabar.Caption = "Adicionar"
        
        If modo = "A" And UCase(STIPO) = "O" And Trim(Txt_Tipo_Concepto.Text) = "4" And Trim(Txt_Concepto.Text) = "47" Then
          Call MsgBox("No se permite el ingreso de tardanzas para el modo de calculo Automatico", vbExclamation, "Mensaje")
          Exit Sub
        End If
        
        If modo = "A" And UCase(STIPO) = "E" And Trim(Txt_Tipo_Concepto.Text) = "4" And Trim(Txt_Concepto.Text) = "46" Then
          Call MsgBox("No se permite el ingreso de tardandas para el modo de calculo Automatico", vbExclamation, "Mensaje")
          Exit Sub
        End If
        
        
        TxtTip_Trabajador = STIPO
        If DevuelveCampo("select dbo.Rh_Obtiene_Flg_Periodo_Concepto('" & STIPO & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "')", cCONNECT) = "S" Then
            Label10.Visible = True
            Txt_Periodo.Visible = True
        Else
            Label10.Visible = False
            Txt_Periodo.Visible = False
        End If
        Me.DTPicker1.Visible = False
        Me.DTPicker2.Visible = False
        Label24.Visible = False
        Label25.Visible = False
        TxtCod_Trabajador.SetFocus

    Case "MODIFICAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        
        Saccion = "U"
        frm_Grabar.Enabled = False
        Fra_Ingreso_Conceptos.Caption = "Modificar Conceptos"
        Txt_Codigo = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
        Txt_Importe = GridEX1.Value(GridEX1.Columns("Importe").Index)
        Txt_Periodo1 = GridEX1.Value(GridEX1.Columns("Periodo").Index)
        'Me.txtGlosam = GridEX1.Value(GridEX1.Columns("Glosa").Index)
        Fra_Ingreso_Conceptos.Visible = True
            
        If DevuelveCampo("select dbo.Rh_Obtiene_Flg_Periodo_Concepto('" & STIPO & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "')", cCONNECT) = "S" Then
            Label11.Visible = True
            Txt_Periodo1.Visible = True
        Else
            Label11.Visible = False
            Txt_Periodo1.Visible = False
        End If
        Txt_Importe.SetFocus

    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        frm_Grabar.Enabled = False
        Saccion = "D"
        Eliminar
        mostrar
    Case "IMPRIMIR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Reporte_excel

    Case "SALIR"
        Vok = False
        Unload Me

    End Select
End Sub

Sub Cargar_Cafeteria()

Dim sql As String
On Error GoTo hand
    
    strSQL = "EXEC RH_CARGA_DATA_CAFETERIA '" & scod_fabrica & "','" & STIPO & "','" & Snum_corre_planilla & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "'"
    'Call ExecuteSQL(cCONNECT, strSQL)
    If ExecuteSQL(cCONNECT, strSQL) = -1 Then
    mostrar
    End If
    
Exit Sub
hand:
    ErrorHandler err, "Cargar cafeteria"

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName
    Case "BUSCAR"
    mostrar
    
    If Flg_VacPagParc = "S" And Me.Txt_Tipo_Concepto.Text = "1" And Me.Txt_Concepto.Text = "23" Then
            Me.Label6.Visible = False
            Me.Txt_Tareo.Visible = False
            Label23.Visible = True
            Txt_Dias.Visible = True
            Fra_Vacaciones.Enabled = True
    Else
            Me.Label6.Visible = True
            Me.Txt_Tareo.Visible = True
            Label23.Visible = False
            Txt_Dias.Visible = False
            Me.Label10.Visible = False
            Me.Txt_Periodo.Visible = False
            Fra_Vacaciones.Enabled = True
    End If
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    Fra_Ingreso_Conceptos.Visible = True
    Grabar

    If Vok = True Then
        Call FunctButt1_ActionClick(1, 0, "ADICIONAR")
    End If

Case "CANCELAR"
    Fra_Ingreso_Conceptos.Visible = False
    Vok = False

End Select
End Sub


Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "CARGAINCFIJO"
        Call Incentivos
End Select
End Sub

Sub Incentivos()
On Error GoTo hand
    strSQL = "EXEC RH_PLANILLA_LEE_INCENTIVO_FIJO_144 '" & scod_fabrica & "', '" & Snum_corre_planilla & "', '" & STIPO & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    Exit Sub
hand:
    ErrorHandler err, "Sistema De Planillas"
End Sub

Private Sub Txt_Dias_GotFocus()
        Txt_Dias = DateDiff("D", DTPicker1.Value, DTPicker2.Value) + 1
End Sub

Private Sub Txt_Dias_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
Else
    Call SoloNumeros(Txt_Dias, KeyAscii, False)
End If

End Sub

Private Sub txtGlosam_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt3.SetFocus
    End If
End Sub

Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Txt_Codigo = Format(Txt_Codigo, "0000")
        Txt_Importe.SetFocus
End If

End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Concepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
        Else
            Call Me.BUSCA_CONCEPTO(1)
        End If
        FunctButt2.SetFocus
    End If
End Sub


Private Sub Txt_Des_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Des_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTO(3)
        Else
            Call Me.BUSCA_TIPOCONCEPTO(2)
        End If
        Txt_Concepto.SetFocus
    End If
End Sub

Private Sub Txt_Importe_GotFocus()
SelectionText Txt_Importe
End Sub

Private Sub Txt_Importe_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If Txt_Periodo1.Visible = True Then
            Txt_Periodo1.SetFocus
        Else
            Me.txtGlosam.SetFocus
            SelectionText Me.txtGlosam
           'FunctButt3.SetFocus
        End If
Else
    Call SoloNumeros(Txt_Importe, KeyAscii, True, 2)
End If
End Sub

Private Sub Txt_Periodo_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If Me.Txt_Tareo.Visible = False Then
            SendKeys "{TAB}"
            'Cmd_Grabar.SetFocus
        Else
            Me.txtGlosa.SetFocus
        End If
Else
    If Me.Txt_Tareo.Visible = True Then
        Call SoloNumeros(Txt_Tareo, KeyAscii, False)
    End If
End If
Call SoloNumeros(Me.Txt_Periodo, KeyAscii, False, 2)
End Sub

Private Sub Txt_Periodo1_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        'FunctButt3.SetFocus
        Me.txtGlosam.SetFocus
Else
    Call SoloNumeros(Txt_Periodo1, KeyAscii, False)
End If
End Sub

Private Sub Txt_Tareo_GotFocus()
    SelectionText Txt_Tareo
End Sub

Private Sub Txt_Tareo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If Txt_Periodo.Visible = True Then
            Txt_Periodo.SetFocus
            
        Else
            Me.txtGlosa.SetFocus
            'Cmd_Grabar.SetFocus
        End If
        
Else
    Call SoloNumeros(Txt_Tareo, KeyAscii, True, 2)
End If
End Sub

Private Sub Txt_Tipo_Concepto_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo_Concepto.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTO(3)
            
            
        Else
            Call Me.BUSCA_TIPOCONCEPTO(1)
        End If
       Txt_Concepto.SetFocus
    End If

End Sub

Public Sub BUSCA_TIPOCONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipos_Concepto_Planilla WHERE Tip_Concepto = '" & Trim(Me.Txt_Tipo_Concepto.Text) & "'"
                    Me.Txt_Des_Tipo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Tipos_Concepto_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_Tipo.Text) & "%' ORDER BY Tip_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción AS 'Descripción' FROM Rh_Tipos_Concepto_Planilla ORDER BY Tip_Concepto"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo_Concepto = Trim(codigo)
                        Me.Txt_Des_Tipo = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    Txt_Concepto.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub

Public Sub BUSCA_CONCEPTO(Tipo As Integer)
Dim Sflg As String
Sflg = "S"
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & STIPO & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' and Cod_Concepto='" & Txt_Concepto & "'"
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
'        Case 2, 3:
'                    Dim oTipo As New frmBusqGeneral
'                    Dim rs As New ADODB.Recordset
'                    Set oTipo.oParent = Me
'
'                    If Tipo = 2 Then
'                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & sTipo & "','" & Txt_Tipo_Concepto & "'"
'                    Else
'                        'oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND Flg_Modificable='" & Sflg & "'"
'                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & sTipo & "','" & Txt_Tipo_Concepto & "'"
'
'                    End If
'
'                    oTipo.Cargar_Datos
'                    oTipo.DGridLista.Columns(2).Width = 3500
'                    oTipo.Show 1
'                    If Codigo <> "" Then
'                        Me.Txt_Concepto = Trim(Codigo)
'                        Me.Txt_Desconcepto = Trim(Descripcion)
'
'                    End If
'                    Set oTipo = Nothing
'                    Set rs = Nothing
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub
Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "Rh_Sm_Muestra_Conceptos_Planilla_Ano_Mes_Excepcion '" & scod_fabrica & "','" & STIPO & "','" & Snum_corre_planilla & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & vusu & "'"
    

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Call configuragrilla
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub configuragrilla()
    GridEX1.Columns("Num_Corre_Planilla").Width = 0
    GridEX1.Columns("Tip_Planilla").Width = 0
    GridEX1.Columns("Cod_Fabrica").Width = 0
    GridEX1.Columns("Total").Width = 0
    
    GridEX1.Columns("Codigo").Width = 700
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
      
    GridEX1.Columns("Trabajador").Width = 3500
    GridEX1.Columns("Trabajador").Caption = "Trabajador"
    GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Costo").Width = 3000
    GridEX1.Columns("Costo").Caption = "Centro Costo"
    GridEX1.Columns("Costo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Concepto").Width = 800
    
    
   GridEX1.Columns("Importe").Width = 1000
   GridEX1.Columns("Importe").Caption = "Importe"
   GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("Importe").Format = "#,##0.00"
    
   GridEX1.Columns("Fec_Cese").Width = 1200
   GridEX1.Columns("Fec_Cese").Caption = "Fecha Cese"
   GridEX1.Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Fec_Cese").Width = 1200
   GridEX1.Columns("Fec_Cese").Caption = "Fecha Cese"
   GridEX1.Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter
   
   
   GridEX1.Columns("Periodo").Width = 1000
   GridEX1.Columns("Periodo").Caption = "Periodo"
   GridEX1.Columns("Periodo").HeaderAlignment = jgexAlignCenter
   
   
   GridEX1.Columns("Ingreso").Width = 1200
   GridEX1.Columns("Ingreso").Caption = "Ingreso"
   GridEX1.Columns("Ingreso").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Ingreso").Width = 1200
   GridEX1.Columns("Ingreso").Caption = "Ingreso"
   GridEX1.Columns("Ingreso").HeaderAlignment = jgexAlignCenter
   
   
   GridEX1.Columns("Sel").Width = 400
   GridEX1.Columns("Sel").Caption = "Sel"
   GridEX1.Columns("Sel").HeaderAlignment = jgexAlignCenter
   
       
    GridEX1.Columns("GLOSA").Width = 2000
    GridEX1.Columns("GLOSA").Caption = "GLOSA"
    GridEX1.Columns("GLOSA").HeaderAlignment = jgexAlignCenter
        
    GridEX1.Columns("Neto").Width = 800
    GridEX1.Columns("Neto").Caption = "Neto"
    GridEX1.Columns("Neto").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Prendas").Width = 800
    GridEX1.Columns("Prendas").Caption = "Prendas"
    GridEX1.Columns("Prendas").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("Neto").Format = "#,##0.00"
    GridEX1.Columns("Prendas").Format = "#,##0.00"
    
    
    Txt_Monto = Format(GridEX1.Value(GridEX1.Columns("tOTAL").Index), "#,##0.00")
End Sub


Sub Grabar()
Dim sRows As Integer
On Error GoTo hand
If Txt_Importe = 0 And Saccion <> "I" Then
    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
    Txt_Importe.SetFocus
    Exit Sub
End If

If Txt_Tareo = 0 And Saccion = "I" And (Me.Txt_Tipo_Concepto.Text <> "1" And Me.Txt_Concepto.Text <> "23") Then
    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
    Txt_Tareo.SetFocus
    Exit Sub
End If

If Saccion = "I" And (Me.Txt_Tipo_Concepto.Text + Me.Txt_Concepto.Text <> "123") Then
    Txt_Importe = Txt_Tareo
    Txt_Codigo = TxtCod_Trabajador
End If

If Saccion = "I" And (Me.Txt_Tipo_Concepto.Text + Me.Txt_Concepto.Text = "123") Then
    Txt_Importe = simporte_vacaciones
    Txt_Codigo = TxtCod_Trabajador
End If

If Saccion = "U" Then
    Txt_Periodo = Txt_Periodo1
    Me.txtGlosa = Me.txtGlosam
End If


strSQL = "EXEC Rh_Up_Adicionar_Conceptos_Planilla_Extra '" & Saccion & "','" & STIPO & "','" & Snum_corre_planilla & _
"','" & scod_fabrica & "','" & STIPO & "','" & Txt_Codigo & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & Txt_Importe & "','" & sAno & "','" & sMes & "','" & vusu & "','" & ComputerName & "','" & Txt_Periodo & "','" & Me.txtGlosa & "','" & Txt_Dias & "',0,'" & Format(DTPicker1, "dd/mm/yyyy") & "','" & Format(DTPicker2, "dd/mm/yyyy") & "'"
        

Call ExecuteSQL(cCONNECT, strSQL)
Txt_Periodo = ""
Txt_Periodo1 = ""
mostrar
Vok = True
Fra_Ingreso_Conceptos.Visible = False

          
Exit Sub
hand:
    ErrorHandler err, "Sistema De Planillas"
End Sub

'jjj
Sub Eliminar()
Dim sql As String
Dim codigos As String

On Error GoTo hand
    
    Saccion = "D"
   sTit = "Eliminar Este Concepto del Trabajador"
    
   If MsgBox("Desea Eliminar Concepto Trabajador...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    codigos = conceptosSelc
    
    If Trim(codigos) = "" Then
        Call MsgBox("Selecione los trabajadores", vbInformation, "Mensaje")
        Exit Sub
    End If
 
    strSQL = "EXEC Rh_Up_Adicionar_Conceptos_Planilla_Extra 'D','" & STIPO & "','" & Snum_corre_planilla & _
    "','" & scod_fabrica & "','" & STIPO & "','" & codigos & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & Txt_Importe & "',0,'" & sAno & "','" & sMes & "','','','','',0,'" & Format(DTPicker1, "DD/MM/YYYY") & "','" & Format(DTPicker2, "DD/MM/YYYY") & "'"
    
    Call ExecuteSQL(cCONNECT, strSQL)
   
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "Sistema De Planillas"
End Sub

Sub Reporte_excel()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim Dtipo As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rh_Conceptos_Tareo.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, SanoSemana, Txt_Concepto + "-" + Txt_Desconcepto
    Screen.MousePointer = vbNormal
    oo.Visible = True
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Consulta de Mov. Tela Cruda " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    If Txt_Tareo.Visible = True Then
        Txt_Tareo.SetFocus
    Else
        Me.Txt_Periodo.SetFocus
    End If
End If
End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Cmd_Grabar.SetFocus
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        If Txt_Tareo.Visible = False Then
            Me.Txt_Periodo.SetFocus
        Else
            Txt_Tareo.SetFocus
        End If
    End If
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null "
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador='" & STIPO & "' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null"
    'oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & Scod_Fabrica & "' and Fec_Cese is null"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(codigo) <> "" Then
    TxtTip_Trabajador.Text = codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub

