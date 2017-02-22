VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frm_Ing_Prestamo 
   Caption         =   "Adicionar Prestamo"
   ClientHeight    =   6945
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7575
   LinkTopic       =   "Form1"
   ScaleHeight     =   6945
   ScaleWidth      =   7575
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2880
      TabIndex        =   14
      Top             =   6420
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frm_Ing_Prestamo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7575
      Begin VB.PictureBox FrmInfoLineaCredito 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   1290
         Left            =   4920
         ScaleHeight     =   1260
         ScaleWidth      =   2475
         TabIndex        =   41
         Top             =   1680
         Visible         =   0   'False
         Width           =   2505
         Begin VB.Label LblLC_Disponible 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "0.00"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004000&
            Height          =   165
            Left            =   1950
            TabIndex        =   48
            Top             =   1005
            Width           =   360
         End
         Begin VB.Label LblLC_Consumido 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "0.00"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004000&
            Height          =   165
            Left            =   1950
            TabIndex        =   47
            Top             =   720
            Width           =   360
         End
         Begin VB.Label LblLC_Monto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "0.00"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004000&
            Height          =   165
            Left            =   1950
            TabIndex        =   46
            Top             =   450
            Width           =   360
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "CONSUMIDO :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004000&
            Height          =   165
            Index           =   3
            Left            =   195
            TabIndex        =   45
            Top             =   720
            Width           =   1050
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   0
            X1              =   0
            X2              =   5880
            Y1              =   270
            Y2              =   270
         End
         Begin VB.Label Lbl1 
            Alignment       =   2  'Center
            Caption         =   "INFO LINEA DE CREDITO"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004000&
            Height          =   180
            Index           =   0
            Left            =   0
            TabIndex        =   44
            Top             =   60
            Width           =   2495
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "MONTO :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004000&
            Height          =   165
            Index           =   1
            Left            =   195
            TabIndex        =   43
            Top             =   450
            Width           =   675
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "DISPONIBLE :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004000&
            Height          =   165
            Index           =   2
            Left            =   195
            TabIndex        =   42
            Top             =   1000
            Width           =   1050
         End
      End
      Begin VB.Frame FrmDocumento 
         Height          =   765
         Left            =   240
         TabIndex        =   33
         Top             =   4350
         Width           =   7245
         Begin VB.CommandButton CmdValida_Comprobante 
            Caption         =   "Validar Comprobante"
            Height          =   495
            Left            =   5940
            TabIndex        =   40
            Top             =   170
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtTipDocu 
            Height          =   315
            Left            =   1950
            TabIndex        =   36
            Top             =   270
            Width           =   705
         End
         Begin VB.TextBox txtSerie 
            Height          =   315
            Left            =   3300
            TabIndex        =   35
            Top             =   270
            Width           =   795
         End
         Begin VB.TextBox txtNumero 
            Height          =   315
            Left            =   4770
            TabIndex        =   34
            Top             =   270
            Width           =   1095
         End
         Begin VB.Label Label13 
            Caption         =   "Tip Doc"
            Height          =   225
            Left            =   60
            TabIndex        =   39
            Top             =   300
            Width           =   645
         End
         Begin VB.Label Label14 
            Caption         =   "Serie"
            Height          =   255
            Left            =   2760
            TabIndex        =   38
            Top             =   330
            Width           =   555
         End
         Begin VB.Label Label15 
            Caption         =   "Numero"
            Height          =   255
            Left            =   4110
            TabIndex        =   37
            Top             =   330
            Width           =   555
         End
      End
      Begin VB.ComboBox Cbo_Clase 
         Height          =   315
         Left            =   2160
         TabIndex        =   6
         Top             =   2160
         Width           =   2535
      End
      Begin VB.Frame Fra_TipoTrabajador 
         Height          =   975
         Left            =   120
         TabIndex        =   19
         Top             =   120
         Width           =   7335
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   2040
            MaxLength       =   1
            TabIndex        =   1
            Top             =   555
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   2520
            MaxLength       =   4
            TabIndex        =   2
            Top             =   555
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   3360
            TabIndex        =   3
            Top             =   555
            Width           =   3825
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   2040
            MaxLength       =   3
            TabIndex        =   21
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   2760
            TabIndex        =   20
            Top             =   240
            Width           =   3705
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   240
            TabIndex        =   23
            Top             =   540
            Width           =   810
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   240
            TabIndex        =   22
            Top             =   225
            Width           =   570
         End
      End
      Begin VB.ComboBox cbo_TipoAplicacion 
         Height          =   315
         Left            =   2160
         TabIndex        =   5
         Top             =   1680
         Width           =   2535
      End
      Begin VB.TextBox Txt_cuotas 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2160
         TabIndex        =   8
         Text            =   "0"
         Top             =   3120
         Width           =   1215
      End
      Begin VB.TextBox Txt_Monto 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   2160
         TabIndex        =   7
         Text            =   "0"
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox Txt_obs 
         Height          =   855
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   12
         Top             =   5310
         Width           =   5295
      End
      Begin VB.ComboBox Cbo_Motivo_Prestamo 
         Height          =   315
         Left            =   2160
         TabIndex        =   4
         Top             =   1200
         Width           =   2535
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
         Height          =   825
         Left            =   240
         TabIndex        =   27
         Top             =   3510
         Width           =   7245
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   3480
            TabIndex        =   10
            Top             =   225
            Width           =   570
         End
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   1935
            TabIndex        =   9
            Top             =   225
            Width           =   690
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   4080
            TabIndex        =   30
            Top             =   270
            Width           =   3075
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   2760
            TabIndex        =   29
            Top             =   285
            Width           =   675
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   75
            TabIndex        =   28
            Top             =   285
            Width           =   330
         End
      End
      Begin VB.Frame Fra_Periodo_Mensual 
         Height          =   855
         Left            =   240
         TabIndex        =   25
         Top             =   3480
         Width           =   7215
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   1920
            TabIndex        =   11
            Top             =   300
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "MMMMyyyy"
            Format          =   109182979
            CurrentDate     =   38762
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes Aplicacion"
            Height          =   195
            Left            =   90
            TabIndex        =   26
            Top             =   360
            Width           =   1410
         End
      End
      Begin MSComCtl2.DTPicker DTPano 
         Height          =   300
         Left            =   6480
         TabIndex        =   31
         Top             =   1200
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   109182979
         CurrentDate     =   38779
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Periodo Vacacional"
         Height          =   195
         Left            =   4920
         TabIndex        =   32
         Top             =   1200
         Width           =   1380
      End
      Begin VB.Label Label10 
         Caption         =   "Clase Planilla"
         Height          =   255
         Left            =   360
         TabIndex        =   24
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Aplicacion"
         Height          =   195
         Left            =   360
         TabIndex        =   18
         Top             =   1680
         Width           =   1095
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nº Cuotas"
         Height          =   195
         Left            =   360
         TabIndex        =   17
         Top             =   3120
         Width           =   720
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Monto"
         Height          =   195
         Left            =   360
         TabIndex        =   16
         Top             =   2640
         Width           =   450
      End
      Begin VB.Label Label2 
         Caption         =   "Observaciones"
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   5280
         Width           =   1095
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Motivo Prestamo"
         Height          =   195
         Left            =   360
         TabIndex        =   13
         Top             =   1200
         Width           =   1185
      End
   End
End
Attribute VB_Name = "frm_Ing_Prestamo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public Saccion As String
Public Sec As String

Private Sub Cbo_Clase_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
End If

End Sub

Private Sub Cbo_Motivo_Prestamo_Click()
FrmDocumento.Visible = False
If DevuelveCampo("select dbo.RH_FLG_TIENDA('" & Trim(Left(Cbo_Motivo_Prestamo, 3)) & "')", cCONNECT) = "S" Then
    FrmDocumento.Visible = True
    
    VALIDAR_DOCUM_ERP = DevuelveCampo("SELECT RTRIM(VALIDAR_DOCUM_ERP) FROM RH_MOTIVO_PRESTAMO WHERE COD_MOTIVO='" & Trim(Left(Cbo_Motivo_Prestamo, 3)) & "'", cCONNECT)

    If Len(VALIDAR_DOCUM_ERP) > 0 Then
        CmdValida_Comprobante.Visible = True
        Txt_Monto.Enabled = False
        Txt_cuotas.Enabled = False
        DTPicker1.Enabled = False
    Else
        CmdValida_Comprobante.Visible = False
        Txt_Monto.Enabled = True
        Txt_cuotas.Enabled = True
        DTPicker1.Enabled = True
    End If
    txtTipDocu.Enabled = True
    txtSerie.Enabled = True
    txtNumero.Enabled = True
    
    If Saccion = "I" Then
        txtTipDocu.Text = ""
        txtSerie.Text = ""
        txtNumero.Text = ""
        Txt_Monto.Text = "0.00"
    End If
    If Saccion = "I" And VALIDAR_DOCUM_ERP = "MANUAL" Then
        Txt_Monto.Enabled = True
    End If
    If Saccion = "U" And Len(VALIDAR_DOCUM_ERP) > 0 Then
        CmdValida_Comprobante.Visible = False
        Cbo_Motivo_Prestamo.Enabled = False
        txtTipDocu.Enabled = False
        txtSerie.Enabled = False
        txtNumero.Enabled = False
    End If
Else
    Txt_Monto.Enabled = True
    Txt_cuotas.Enabled = True
    DTPicker1.Enabled = True
End If

If Trim(Left(Cbo_Motivo_Prestamo, 3)) = "02" Then
        DTPano.Visible = True
        Label12.Visible = True
Else
        DTPano.Visible = False
        Label12.Visible = False
End If
End Sub

Private Sub Cbo_Motivo_Prestamo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
End If

End Sub

Private Sub cbo_TipoAplicacion_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
End If
End Sub


Private Sub CmdValida_Comprobante_Click()
On Error GoTo hand
Dim rstAux As ADODB.Recordset

    If txtSerie.Text = "" Or txtSerie.Text = "000" Then
        Call MsgBox("Ingrese la serie", vbInformation, "")
        Exit Sub
    End If
            
    If txtNumero.Text = "" Or txtNumero.Text = "00000000" Then
        Call MsgBox("Ingrese la numero documento", vbInformation, Me.Caption)
        Exit Sub
    End If
    If txtTipDocu = "" Then
        Call MsgBox("Ingrese la numero documento", vbInformation, Me.Caption)
        Exit Sub
    End If
    
    If Txt_Monto.Enabled = True Then
       If Len(Txt_Monto.Text) = 0 Then
          Call MsgBox("Ingrese el Monto", vbInformation, Me.Caption)
          Exit Sub
       End If
       If CDbl(Txt_Monto.Text) = 0 Then
          Call MsgBox("Ingrese el Monto", vbInformation, Me.Caption)
          Exit Sub
       End If
    End If
    
    strSQL = "RH_MUESTRA_IMPORTE_COMPROBANTE_ERP '" & Txtcod_Fabrica & "','" & TxtTip_Trabajador & "'," & _
             "'" & TxtCod_Trabajador & "','" & Trim(Left(Cbo_Motivo_Prestamo, 3)) & "'," & _
             "'" & txtTipDocu & "','" & txtSerie & "','" & txtNumero & "'," & Txt_Monto.Text & ""

    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Txt_Monto.Text = Format(rstAux!IMP_TOTAL, "####0.00")
    Txt_cuotas.Text = Format(rstAux!Tope_Cuota, "####0")
    Txt_Monto.Enabled = False
    Txt_cuotas.Enabled = False
    txtTipDocu.Enabled = False
    txtSerie.Enabled = False
    txtNumero.Enabled = False
    
    If TxtTip_Trabajador.Text = "E" And Saccion = "I" Then
       If Year(Date) = 2018 And Month(Date) = 1 And Day(Date) <= 27 Then
          DTPicker1.Value = Date
          DTPicker1.Enabled = False
       ElseIf Day(Date) > 25 Then
          DTPicker1.Value = DateAdd("M", 1, Date)
          DTPicker1.Enabled = False
       End If
    Else
       DTPicker1.Enabled = True
    End If
    
    Set rstAux = Nothing

Exit Sub
hand:
    Txt_Monto.Text = "0.00"
    Txt_cuotas.Text = "0"
    ErrorHandler err, "Cuenta Corriente"
    
End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
        KeyAscii = 0
        If FrmDocumento.Enabled = True Then
           txtTipDocu.SetFocus
        Else
             Txt_obs.SetFocus
        End If
End If
End Sub

Private Sub Form_Load()
    FrmDocumento.Visible = False
    Fill_Prestamo
    Fill_Tipo_Aplicacion
    Fillclase
    DTPicker1.Value = Date
    SxTxtCod_Trabajador = ""
    SxTxtTip_Trabajador = ""
    SxTxtNom_Trabajador = ""
    If Txtcod_Fabrica = "001" And TxtTip_Trabajador = "O" Then
        fraSemana.Visible = True
        Fra_Periodo_Mensual.Visible = False
    Else
        fraSemana.Visible = False
        Fra_Periodo_Mensual.Visible = True
    End If
    DTPano.Visible = False
    Label12.Visible = False
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
     Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub Txt_cuotas_GotFocus()
SelectionText Txt_cuotas
End Sub

Private Sub Txt_cuotas_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        
        SendKeys "{TAB}"
        
Else
    Call SoloNumeros(Txt_cuotas, KeyAscii, True, 2)
End If

End Sub

Private Sub Txt_Monto_GotFocus()
SelectionText Txt_Monto
End Sub

Private Sub Txt_Monto_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
Else
    Call SoloNumeros(Txt_Monto, KeyAscii, True, 2)
End If

End Sub

Private Sub Txt_Prestamo_KeyPress(KeyAscii As Integer)
End Sub


Private Sub Fill_Prestamo()
Dim rstAux As ADODB.Recordset
    
    'strSQL = "select Cod_Motivo,Descripcion from Rh_Motivo_Prestamo"
    strSQL = "RH_MUESTRA_MOTIVOS_CTA_CTE '" & vusu & "' "
    
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Motivo_Prestamo.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Motivo_Prestamo.AddItem !Cod_Motivo & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Motivo_Prestamo.ListCount > 0 Then Cbo_Motivo_Prestamo.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub Fill_Tipo_Aplicacion()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Cod_Motivo_Aplicacion,Descripcion from Rh_Tipo_Aplicacion_Prestamos"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cbo_TipoAplicacion.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cbo_TipoAplicacion.AddItem !Cod_Motivo_Aplicacion & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If cbo_TipoAplicacion.ListCount > 0 Then cbo_TipoAplicacion.ListIndex = 1
    Set rstAux = Nothing
End Sub


Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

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
Set rs = Nothing
End Sub

Private Sub Txt_Obs_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        FunctButt1.SetFocus
End If

End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAnhioSem.Text) <> "" Then Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If

End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    TxtTip_Trabajador.SetFocus
End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    Cbo_Motivo_Prestamo.SetFocus
    Call Mostrar_Info_LinCre
    'TxtNom_Trabajador.SetFocus
End If

End Sub



Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
    Cbo_Motivo_Prestamo.SetFocus
    Call Mostrar_Info_LinCre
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

Private Sub txtSerie_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  txtNumero.SetFocus
End If
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And Me.Visible Then
    KeyAscii = 0
    TxtTip_Trabajador = UCase(TxtTip_Trabajador)
    If Txtcod_Fabrica = "001" And TxtTip_Trabajador = "O" Then
    
        If Saccion = "I" Then
            txtAnhioSem.Text = Format(Date, "yyyy")
            txtSemana.Text = DevuelveCampo("SELECT dbo.RH_DEVUELVE_SEMANA_DEL_DIA('" & Date & "')", cCONNECT)
            Call Me.BUSCA_SEMANA(1)
        End If
        
        fraSemana.Visible = True
        Fra_Periodo_Mensual.Visible = False
    Else
        fraSemana.Visible = False
        Fra_Periodo_Mensual.Visible = True
    End If
    Call Mostrar_Info_LinCre
    TxtCod_Trabajador.SetFocus
   
End If

End Sub

Sub Grabar()
Dim sRows As Integer
Dim SMES As String
Dim SANO As String
Dim svacaciones As String
Dim Tope_Cuota As Integer
On Error GoTo hand

SANO = Format(DTPicker1, "yyyy")
SMES = Format(DTPicker1, "mm")
sPeriodo = Format(DTPano, "yyyy")

If Txtcod_Fabrica.Text = "" Or txtSerie.Text = "000" Then
    Call MsgBox("Ingrese la fabrica", vbInformation, Me.Caption)
    Exit Sub
End If

If TxtTip_Trabajador.Text = "" Then
    Call MsgBox("Ingrese el Tipo Trabajador", vbInformation, Me.Caption)
    Exit Sub
End If

If TxtCod_Trabajador.Text = "" Then
    Call MsgBox("Ingrese el Codigo del Trabajador", vbInformation, Me.Caption)
    Exit Sub
End If

If DevuelveCampo("select dbo.RH_FLG_TIENDA('" & Trim(Left(Cbo_Motivo_Prestamo, 3)) & "')", cCONNECT) = "S" Then

        If txtSerie.Text = "" Or txtSerie.Text = "000" Then
            Call MsgBox("Ingrese la serie", vbInformation, "")
            Exit Sub
        End If
        
        If txtNumero.Text = "" Or txtNumero.Text = "00000000" Then
            Call MsgBox("Ingrese la numero documento", vbInformation, "")
            Exit Sub
        End If
        If txtTipDocu = "" Then
            Call MsgBox("Ingrese la numero documento", vbInformation, Me.Caption)
            Exit Sub
        End If
        If Len(Txt_Monto) = 0 Then
            Call MsgBox("Ingrese el monto", vbInformation, Me.Caption)
            Exit Sub
        End If
        If CDbl(Txt_Monto) = 0 Then
            Call MsgBox("Ingrese el monto", vbInformation, Me.Caption)
            Exit Sub
        End If
        
        If CmdValida_Comprobante.Visible = True Then
            If txtTipDocu.Enabled = True Then
                Call MsgBox("Favor de Validar el Comprobante..", vbInformation, Me.Caption)
                Exit Sub
            End If
            
            If TxtTip_Trabajador.Text = "E" Then
               If Year(Date) = 2018 And Month(Date) = 1 And Day(Date) <= 27 Then
                  Tope_Cuota = 2
               ElseIf CDbl(Txt_Monto.Text) < 200 Then
                  Tope_Cuota = 1
               Else
                  Tope_Cuota = 2
               End If
            ElseIf TxtTip_Trabajador.Text = "O" Then
               If CDbl(Txt_Monto.Text) < 150 Then
                  Tope_Cuota = 4
               Else
                  Tope_Cuota = 6
               End If
            End If
            
            If CInt(Txt_cuotas) > Tope_Cuota Then
               MsgBox "La cantidad de Cuotas excede el Tope (" + CStr(Tope_Cuota) + ")..", vbInformation, Me.Caption
               Exit Sub
            End If
        End If
End If

If Txtcod_Fabrica = "001" And TxtTip_Trabajador = "O" Then
    SMES = txtSemana
    SANO = txtAnhioSem
End If

strSQL = "EXEC Rh_Up_Prestamo_Personal '" & Saccion & "','" & _
                                            Txtcod_Fabrica & "','" & _
                                            TxtTip_Trabajador & "','" & _
                                            TxtCod_Trabajador & "','" & _
                                            Sec & "','" & _
                                            Txt_Monto & "','" & _
                                            Txt_cuotas & "','" & _
                                            Left(cbo_TipoAplicacion, 3) & "','" & _
                                            SANO + SMES & "','" & _
                                            Txt_obs & _
                                            "','','','','" & _
                                            Left(Cbo_Motivo_Prestamo, 3) & _
                                            "','" & _
                                            Left(Cbo_Clase, 2) & _
                                            "','S',0,null,'" & _
                                            vusu & _
                                            "','" & _
                                            sPeriodo & _
                                            "','" & _
                                            Trim(txtTipDocu.Text) & _
                                            "','" & _
                                            Trim(txtSerie.Text) & _
                                            "','" & _
                                            Trim(txtNumero.Text) & "' "
    
Call ExecuteSQL(cCONNECT, strSQL)

SxTxtTip_Trabajador = TxtTip_Trabajador
SxTxtCod_Trabajador = TxtCod_Trabajador
SxTxtNom_Trabajador = TxtNom_Trabajador

Unload Me
          
Exit Sub
hand:
    ErrorHandler err, "Cuenta Corriente"
End Sub


Private Sub Fillclase()
Dim rstAux As ADODB.Recordset
    
'    strSQL = "select Cod_Clase_Planilla,Descripcion_Clase_Planilla from Rh_Clases_Planilla where flg_status_vigente ='S'"
    strSQL = "EXEC RH_MUESTRA_USUARIO_CLASE_PLANILLA '" & vusu & "'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Clase.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Clase.AddItem !cod_clase_planilla & " " & !Descripcion_Clase_Planilla
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Clase.ListCount > 0 Then Cbo_Clase.ListIndex = 0
    Set rstAux = Nothing
End Sub

Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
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
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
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
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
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



Private Sub TxtTip_Trabajador_LostFocus()
    TxtTip_Trabajador_KeyPress 13
End Sub
'''====================================
Private Sub txtTipDocu_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_Opcion("Cod_TipDoc", "Des_TipDoc", "CN_TIPOSDOCUM  where flg_tienda= 's' and ", txtTipDocu, txtTipDocu, 1, Me)
        txtSerie.SetFocus
    End If
End Sub
Private Sub txtSerie_LostFocus()
    txtSerie.Text = Right("000" + Trim(txtSerie.Text), 3)
End Sub

Private Sub txtNumero_LostFocus()
    txtNumero.Text = Right("00000000" + Trim(txtNumero.Text), 8)
    
End Sub
Private Sub txtNumero_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        'FunctButt1.SetFocus
        Txt_obs.SetFocus
End If
 
End Sub

Public Sub Busca_Opcion(strCampo1 As String, strCampo2 As String, strTabla As String, TxtCod As TextBox, txtDes As TextBox, Opcion As Integer, frmME As Form)
On Error GoTo Fin

Dim rstAux As ADODB.Recordset, strSQL As String

    strSQL = "Select " & strCampo1 & " AS Cod," & strCampo2 & " as Descripcion from " & strTabla

    TxtCod = Trim(TxtCod)
    txtDes = Trim(TxtCod) 'Trim(txtDes)
    
    
    Select Case Opcion
    Case 1: strSQL = strSQL & strCampo1 & " like '%" & TxtCod & "%'"
    Case 2: strSQL = strSQL & strCampo2 & " like '%" & txtDes & "%'"
    End Select
    
    strSQL = strSQL & " ORDER BY " & strCampo2 & " ASC "
    
    TxtCod = ""
    txtDes = ""
    
    With frmBusqGeneral
        Set .oParent = frmME
        .sQuery = strSQL
        .Cargar_Datos
        
        frmME.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        Else
          frmME.Codigo = ".."
        End If
        
        If frmME.Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod = Trim(rstAux!cod)
            txtDes = Trim(rstAux!cod) 'Trim(rstAux!Descripcion)
            
'            Select Case opcion
'            Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
'            Case 2: SendKeys "{TAB}"
'            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub

Public Sub Mostrar_Info_LinCre()
On Error GoTo hand
Dim rstAux As ADODB.Recordset
    
    If Len(Txtcod_Fabrica) > 0 And Len(TxtTip_Trabajador) > 0 And Len(TxtCod_Trabajador) > 0 Then
        strSQL = "Rh_Sm_Muestra_LineaCredito_Personal '" & Txtcod_Fabrica & "','" & TxtTip_Trabajador & "'," & _
                 "'" & TxtCod_Trabajador & "','','" & vusu & "'"
    
        Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If Not rstAux.EOF Then
            LblLC_Monto.Caption = Format(rstAux!Monto_Credito, "#,###0.00")
            LblLC_Consumido.Caption = Format(rstAux!Consumido_Int + rstAux!Consumido_Otros, "#,##0.00")
            LblLC_Disponible.Caption = Format(rstAux!disponible, "#,##0.00")
            
            If CDbl(LblLC_Monto.Caption) > 0 Then
               FrmInfoLineaCredito.Visible = True
            Else
               FrmInfoLineaCredito.Visible = False
            End If
            Set rstAux = Nothing
        Else
            FrmInfoLineaCredito.Visible = False
        End If
    Else
        FrmInfoLineaCredito.Visible = False
    End If

Exit Sub
hand:
    ErrorHandler err, "Cuenta Corriente"
End Sub


