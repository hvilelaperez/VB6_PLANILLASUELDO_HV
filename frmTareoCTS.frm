VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmTareoCTS 
   Caption         =   "Registro de Tareo CTS"
   ClientHeight    =   8415
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10995
   LinkTopic       =   "Form1"
   ScaleHeight     =   8415
   ScaleWidth      =   10995
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   7815
      Left            =   30
      TabIndex        =   2
      Top             =   -30
      Width           =   10935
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
         TabIndex        =   23
         Top             =   120
         Width           =   10695
         Begin VB.TextBox Txt_Desconcepto 
            Height          =   300
            Left            =   1920
            TabIndex        =   28
            Top             =   600
            Width           =   2175
         End
         Begin VB.TextBox Txt_Concepto 
            Height          =   300
            Left            =   1440
            TabIndex        =   27
            Top             =   600
            Width           =   495
         End
         Begin VB.TextBox Txt_Des_Tipo 
            Height          =   300
            Left            =   1920
            TabIndex        =   26
            Top             =   240
            Width           =   2175
         End
         Begin VB.TextBox Txt_Tipo_Concepto 
            Height          =   300
            Left            =   1440
            TabIndex        =   25
            Top             =   240
            Width           =   495
         End
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   495
            Left            =   9360
            TabIndex        =   24
            Top             =   240
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   873
            Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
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
            Caption         =   "Concepto"
            Height          =   195
            Left            =   120
            TabIndex        =   30
            Top             =   600
            Width           =   690
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Concepto"
            Height          =   195
            Left            =   120
            TabIndex        =   29
            Top             =   240
            Width           =   1050
         End
      End
      Begin VB.Frame Frame3 
         Height          =   6135
         Left            =   120
         TabIndex        =   13
         Top             =   1680
         Width           =   10695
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
            Height          =   2295
            Left            =   3360
            TabIndex        =   14
            Top             =   3000
            Visible         =   0   'False
            Width           =   3735
            Begin VB.TextBox Txt_Codigo 
               Height          =   285
               Left            =   1680
               MaxLength       =   4
               TabIndex        =   17
               Top             =   360
               Width           =   1095
            End
            Begin VB.TextBox Txt_Importe 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1680
               TabIndex        =   16
               Text            =   "0"
               Top             =   720
               Width           =   1095
            End
            Begin VB.TextBox Txt_Periodo1 
               Height          =   285
               Left            =   1680
               TabIndex        =   15
               Top             =   1080
               Visible         =   0   'False
               Width           =   615
            End
            Begin FunctionsButtons.FunctButt FunctButt3 
               Height          =   510
               Left            =   600
               TabIndex        =   18
               Top             =   1680
               Width           =   2460
               _ExtentX        =   4339
               _ExtentY        =   900
               Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~1~~0~False~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~1~0~3~~0~False~False~&Cancelar~"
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
               Caption         =   "Codigo Trabajador"
               Height          =   195
               Left            =   240
               TabIndex        =   21
               Top             =   360
               Width           =   1305
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Importe"
               Height          =   195
               Left            =   240
               TabIndex        =   20
               Top             =   720
               Width           =   525
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Periodo"
               Height          =   195
               Left            =   240
               TabIndex        =   19
               Top             =   1080
               Visible         =   0   'False
               Width           =   540
            End
         End
         Begin GridEX20.GridEX GridEX1 
            Height          =   5895
            Left            =   75
            TabIndex        =   22
            Top             =   120
            Width           =   10575
            _ExtentX        =   18653
            _ExtentY        =   10398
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
            Column(1)       =   "frmTareoCTS.frx":0000
            Column(2)       =   "frmTareoCTS.frx":00C8
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmTareoCTS.frx":016C
            FormatStyle(2)  =   "frmTareoCTS.frx":02A4
            FormatStyle(3)  =   "frmTareoCTS.frx":0354
            FormatStyle(4)  =   "frmTareoCTS.frx":0408
            FormatStyle(5)  =   "frmTareoCTS.frx":04E0
            FormatStyle(6)  =   "frmTareoCTS.frx":0598
            ImageCount      =   0
            PrinterProperties=   "frmTareoCTS.frx":0678
         End
      End
      Begin VB.Frame frm_Grabar 
         Enabled         =   0   'False
         Height          =   615
         Left            =   120
         TabIndex        =   3
         Top             =   1080
         Width           =   10695
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1440
            MaxLength       =   1
            TabIndex        =   9
            Top             =   240
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1875
            MaxLength       =   4
            TabIndex        =   8
            Top             =   240
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2715
            TabIndex        =   7
            Top             =   240
            Width           =   3105
         End
         Begin VB.CommandButton Cmd_Grabar 
            Caption         =   "Adicionar"
            Height          =   375
            Left            =   9480
            TabIndex        =   6
            Top             =   180
            Width           =   1095
         End
         Begin VB.TextBox Txt_Tareo 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   6600
            TabIndex        =   5
            Text            =   "0"
            Top             =   240
            Width           =   855
         End
         Begin VB.TextBox Txt_Periodo 
            Height          =   285
            Left            =   8520
            TabIndex        =   4
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   120
            TabIndex        =   12
            Top             =   240
            Width           =   810
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Importe"
            Height          =   195
            Left            =   6000
            TabIndex        =   11
            Top             =   240
            Width           =   525
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Periodo"
            Height          =   195
            Left            =   7800
            TabIndex        =   10
            Top             =   240
            Visible         =   0   'False
            Width           =   540
         End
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
      Left            =   9510
      TabIndex        =   0
      Top             =   7890
      Width           =   1335
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   150
      TabIndex        =   1
      Top             =   7770
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmTareoCTS.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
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
      TabIndex        =   33
      Top             =   -30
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
      TabIndex        =   32
      Top             =   -30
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
      Left            =   8670
      TabIndex        =   31
      Top             =   7890
      Width           =   675
   End
End
Attribute VB_Name = "frmTareoCTS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public STIPO As String
Public Saccion As String
Public Snum_corre_planilla As String
Public sano As String
Public smes As String
Dim strSQL As String
Public Vok As Boolean
Public sCod_Fabrica As String
Public SanoSemana As String
Public TipoAdd As String


Private Sub Command1_Click()

End Sub

Private Sub Cmd_Grabar_Click()
Grabar
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
Txt_Tareo = 0
TxtCod_Trabajador.SetFocus

End Sub

Private Sub Form_Load()
Vok = False
TxtTip_Trabajador = STIPO
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
       Saccion = "I"
       frm_Grabar.Enabled = True
       'Fra_Ingreso_Conceptos.Visible = True
       'Txt_Codigo = ""
       'Txt_Importe = 0
       'Txt_Codigo.SetFocus
       TxtTip_Trabajador = STIPO
       If DevuelveCampo("select dbo.Rh_Obtiene_Flg_Periodo_Concepto('" & STIPO & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "')", cCONNECT) = "S" Then
            Label10.Visible = True
            Txt_Periodo.Visible = True
        Else
            Label10.Visible = False
            Txt_Periodo.Visible = False
       End If
       TxtCod_Trabajador.SetFocus
       
    
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Saccion = "U"
    frm_Grabar.Enabled = False
    Fra_Ingreso_Conceptos.Caption = "Modificar Conceptos"
    Txt_Codigo = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
    Txt_Importe = GridEX1.Value(GridEX1.Columns("Importe").Index)
    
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
    ELIMINAR
    mostrar
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Reporte_Excel
Case "SALIR"
    Vok = False
    Unload Me
    

End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "BUSCAR"
    mostrar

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
           FunctButt3.SetFocus
        End If
        
Else
    Call SoloNumeros(Txt_Importe, KeyAscii, True, 2)
End If
End Sub

Private Sub Txt_Periodo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Cmd_Grabar.SetFocus
Else
    Call SoloNumeros(Txt_Tareo, KeyAscii, False)
End If
End Sub

Private Sub Txt_Periodo1_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        FunctButt3.SetFocus
        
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
            Cmd_Grabar.SetFocus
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
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Tipos_Concepto_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_Tipo.Text) & "%' ORDER BY Tip_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción AS 'Descripción' FROM Rh_Tipos_Concepto_Planilla ORDER BY Tip_Concepto"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo_Concepto = Trim(Codigo)
                        Me.Txt_Des_Tipo = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    Txt_Concepto.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub
Public Sub BUSCA_CONCEPTO(Tipo As Integer)
Dim Sflg As String
Sflg = "S"
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & STIPO & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' and Cod_Concepto='" & Txt_Concepto & "' AND Flg_Modificable='" & Sflg & "'"
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_CTS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & STIPO & "','" & Txt_Tipo_Concepto & "','" & sCod_Fabrica & "'"
                    Else
                        'oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND Flg_Modificable='" & Sflg & "'"
                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_CTS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & STIPO & "','" & Txt_Tipo_Concepto & "','" & sCod_Fabrica & "'"
                        
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Concepto = Trim(Codigo)
                        Me.Txt_Desconcepto = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "Rh_CTS_Muestra_Conceptos_Tareo '" & sCod_Fabrica & "','" & STIPO & "','" & Snum_corre_planilla & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & vusu & "'"
    

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("Num_Corre_cts").Width = 0
    GridEX1.Columns("Tip_Planilla").Width = 0
    GridEX1.Columns("Cod_Fabrica").Width = 0
    GridEX1.Columns("Total").Width = 0
    
    GridEX1.Columns("Codigo").Width = 1000
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
      
    GridEX1.Columns("Trabajador").Width = 3500
    GridEX1.Columns("Trabajador").Caption = "Trabajador"
    GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Costo").Width = 3000
    GridEX1.Columns("Costo").Caption = "Centro Costo"
    GridEX1.Columns("Costo").HeaderAlignment = jgexAlignCenter
    
    
    
   GridEX1.Columns("Importe").Width = 1000
   GridEX1.Columns("Importe").Caption = "Importe"
   GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter

    GridEX1.Columns("Importe").Format = "#,##0.00"
    
    
    Txt_Monto = Format(GridEX1.Value(GridEX1.Columns("tOTAL").Index), "#,##0.00")
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Grabar()
Dim sRows As Integer
On Error GoTo hand
If Txt_Importe = 0 And Saccion <> "I" Then
    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
    Txt_Importe.SetFocus
    Exit Sub
End If

If Txt_Tareo = 0 And Saccion = "I" Then
    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
    Txt_Tareo.SetFocus
    Exit Sub
End If

If Saccion = "I" Then
Txt_Importe = Txt_Tareo
Txt_Codigo = TxtCod_Trabajador

End If
If Saccion = "U" Then
    Txt_Periodo = Txt_Periodo1
End If

strSQL = "EXEC Rh_CTS_Up_Adicionar_Conceptos_Tareo '" & Saccion & "','" & STIPO & "','" & Snum_corre_planilla & _
"','" & sCod_Fabrica & "','" & STIPO & "','" & Txt_Codigo & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "',0, '" & Txt_Importe & "','" & vusu & "','" & ComputerName & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)
Txt_Periodo = ""
Txt_Periodo1 = ""
mostrar
Vok = True
Fra_Ingreso_Conceptos.Visible = False

          
Exit Sub
hand:
    ErrorHandler Err, "Sistema De Planillas"
End Sub


Sub ELIMINAR()
Dim sql As String
On Error GoTo hand
    
    Saccion = "D"
   sTit = "Eliminar Este Concepto del Trabajador"
    
   If MsgBox("Desea Eliminar Concepto Trabajador...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
 
    strSQL = "EXEC Rh_CTS_Up_Adicionar_Conceptos_Tareo 'D','" & STIPO & "','" & Snum_corre_planilla & _
    "','" & sCod_Fabrica & "','" & STIPO & "','" & Right(GridEX1.Value(GridEX1.Columns("codigo").Index), 4) & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "',0,'" & Txt_Importe & "'"
    
    Call ExecuteSQL(cCONNECT, strSQL)
   
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Sistema De Planillas"
End Sub



Sub Reporte_Excel()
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
    MsgBox "Hubo error en la impresion del Reporte de Consulta de Mov. Tela Cruda " & Err.Description, vbCritical, "Impresion"
End Sub



Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    Txt_Tareo.SetFocus
End If

End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
        Txt_Tareo.SetFocus
    End If
End Sub
Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & sCod_Fabrica & "' and Fec_Cese is null "
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador='" & STIPO & "' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & sCod_Fabrica & "' and Fec_Cese is null"
    'oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & Scod_Fabrica & "' and Fec_Cese is null"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & sCod_Fabrica & "' and Fec_Cese is null"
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



