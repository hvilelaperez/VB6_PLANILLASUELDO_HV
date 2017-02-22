VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frm_show_planilla_Resumida 
   Caption         =   "Planilla Resumida"
   ClientHeight    =   7860
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12390
   LinkTopic       =   "Form1"
   ScaleHeight     =   7860
   ScaleWidth      =   12390
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Fra_Fecha 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Fecha Impresion"
      Height          =   1815
      Left            =   4920
      TabIndex        =   24
      Top             =   4560
      Visible         =   0   'False
      Width           =   3975
      Begin VB.CommandButton Command3 
         Caption         =   "&Cancelar"
         Height          =   375
         Left            =   2160
         TabIndex        =   28
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton Cmd_Impresion 
         Caption         =   "&Impresion"
         Height          =   375
         Left            =   1080
         TabIndex        =   27
         Top             =   1200
         Width           =   975
      End
      Begin MSComCtl2.DTPicker DtFecha 
         Height          =   300
         Left            =   1920
         TabIndex        =   26
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   109903873
         CurrentDate     =   38951
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "Fecha Impresion"
         Height          =   195
         Left            =   600
         TabIndex        =   25
         Top             =   600
         Width           =   1170
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   8070
      TabIndex        =   10
      Top             =   7320
      Width           =   4260
      _ExtentX        =   7514
      _ExtentY        =   900
      Custom          =   $"frm_show_planilla_Resumida.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   10
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos De Busqueda"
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
      Height          =   1695
      Left            =   30
      TabIndex        =   8
      Top             =   -30
      Width           =   12375
      Begin VB.OptionButton Opt_Ministerio 
         Caption         =   "Oficial - Ministerio"
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   960
         Width           =   1695
      End
      Begin VB.OptionButton Opt_Detalle_Resumen 
         Caption         =   "Detallada-Resumen"
         Height          =   225
         Left            =   120
         TabIndex        =   22
         Top             =   645
         Width           =   1695
      End
      Begin VB.OptionButton Opt_Detallada 
         Caption         =   "Detallada"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   285
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.TextBox Txt_CorrePlanilla 
         Height          =   285
         Left            =   7440
         TabIndex        =   7
         Top             =   240
         Width           =   2055
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   3870
         TabIndex        =   1
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3120
         MaxLength       =   3
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   3120
         ScrollBars      =   1  'Horizontal
         TabIndex        =   2
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   3870
         TabIndex        =   4
         Top             =   600
         Width           =   2295
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Buscar"
         Height          =   495
         Left            =   11040
         TabIndex        =   9
         Top             =   720
         Width           =   1095
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   615
         Left            =   2160
         TabIndex        =   17
         Top             =   870
         Width           =   4215
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   840
            TabIndex        =   18
            Top             =   200
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   109903875
            CurrentDate     =   37887
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes"
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   240
            Width           =   630
         End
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
         Height          =   585
         Left            =   2160
         TabIndex        =   13
         Top             =   870
         Width           =   8445
         Begin VB.CheckBox chkmensual 
            Caption         =   "Mensual"
            Height          =   255
            Left            =   6480
            TabIndex        =   29
            Top             =   240
            Width           =   1695
         End
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2160
            TabIndex        =   6
            Top             =   240
            Width           =   750
         End
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   525
            TabIndex        =   5
            Top             =   240
            Width           =   690
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3000
            TabIndex        =   16
            Top             =   240
            Width           =   3225
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1365
            TabIndex        =   15
            Top             =   285
            Width           =   675
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   45
            TabIndex        =   14
            Top             =   285
            Width           =   330
         End
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla"
         Height          =   195
         Left            =   6360
         TabIndex        =   20
         Top             =   285
         Width           =   930
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   2160
         TabIndex        =   12
         Top             =   285
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   2160
         TabIndex        =   11
         Top             =   645
         Width           =   855
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5655
      Left            =   0
      TabIndex        =   3
      Top             =   1680
      Width           =   12375
      _ExtentX        =   21828
      _ExtentY        =   9975
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frm_show_planilla_Resumida.frx":00F3
      Column(2)       =   "frm_show_planilla_Resumida.frx":01BB
      FormatStylesCount=   6
      FormatStyle(1)  =   "frm_show_planilla_Resumida.frx":025F
      FormatStyle(2)  =   "frm_show_planilla_Resumida.frx":0397
      FormatStyle(3)  =   "frm_show_planilla_Resumida.frx":0447
      FormatStyle(4)  =   "frm_show_planilla_Resumida.frx":04FB
      FormatStyle(5)  =   "frm_show_planilla_Resumida.frx":05D3
      FormatStyle(6)  =   "frm_show_planilla_Resumida.frx":068B
      ImageCount      =   0
      PrinterProperties=   "frm_show_planilla_Resumida.frx":076B
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   7350
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frm_show_planilla_Resumida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public SQL As String
Public Codigo As String
Public Descripcion As String

Private Sub Cmd_Impresion_Click()
Reporte
End Sub

Private Sub Command1_Click()
mostrar
End Sub

Private Sub Command2_Click()

End Sub

Private Sub Command3_Click()
Fra_Fecha.Visible = False
End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
 If KeyCode = 13 Then
        Txt_CorrePlanilla.SetFocus
 End If
End Sub

Private Sub Form_Load()
dtpAnoMes.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            If Opt_Ministerio Then
                Fra_Fecha.Visible = True
                DtFecha.SetFocus
            Else
                Reporte
            End If
        Case "RESUMEN"
            Call REPORTE_RESUMEN
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub Txt_CorrePlanilla_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        Call Me.BUSCAPLANILLA
        Command1.SetFocus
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
            If Fra_Anomes.Visible = True Then dtpAnoMes.SetFocus
            If Fra_Anomes.Visible = False Then txtAnhioSem.SetFocus
            
        End If
        If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
        End If
    End If
End Sub


Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% And cod_Fabrica ='" & Txtcod_Fabrica & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    If Txtcod_Fabrica = "001" Then
                        txtAnhioSem.SetFocus
                        
                    Else
                        dtpAnoMes.SetFocus
                    End If

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Sub mostrar()
Dim SANO As String, smensual As String
Dim SMES As String


On Error GoTo Fin
If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
    SANO = txtAnhioSem
    SMES = txtSemana
    If chkmensual.Value = 1 Then
        smensual = "S"
    Else
        smensual = "N"
    End If
Else
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    smensual = "N"
End If

    If Opt_Detallada Then
    
        If Txt_Tipo = "O" And Left(Txt_CorrePlanilla, 2) <> "03" Then
            strSQL = "rh_sm_muestra_planilla_Detallada '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ",'" & smensual & "'"
            SQL = "rh_sm_muestra_Conceptos_Planilla '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','1','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ",'" & smensual & "'"
        End If
        If Txt_Tipo = "E" And Left(Txt_CorrePlanilla, 2) <> "03" And Txtcod_Fabrica = "002" Then
            strSQL = "rh_sm_muestra_planilla_Detallada_Empleados '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ""
            SQL = "rh_sm_muestra_Conceptos_Planilla '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','1','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ",'" & smensual & "'"
        End If
        
        If (Txt_Tipo = "E" Or Txt_Tipo = "P") And Left(Txt_CorrePlanilla, 2) <> "03" And Txtcod_Fabrica = "001" Then
            strSQL = "rh_sm_muestra_planilla_Detallada_Empleados_cotton '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ""
            SQL = "rh_sm_muestra_Conceptos_Planilla_cotton '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','1','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ""
        End If
        
        If (Txt_Tipo = "E" Or Txt_Tipo = "P") And Left(Txt_CorrePlanilla, 2) = "03" Then
            strSQL = "rh_sm_muestra_planilla_Detallada_Empleados_Gratificacion '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'"
            SQL = "rh_sm_muestra_Conceptos_Planilla_Grati_Empleados '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','1','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ""
        End If
                
        If Txt_Tipo = "O" And Left(Txt_CorrePlanilla, 2) = "03" Then
            strSQL = "rh_sm_muestra_planilla_Detallada_Gratificacion '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'"
            'Alfredo G. 08/07/2016
            'SQL = "rh_sm_muestra_Conceptos_Planilla '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','1','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ""
            SQL = "rh_sm_muestra_Conceptos_Planilla_Grati_Empleados '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','1','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'," & Me.Txt_CorrePlanilla.Tag & ""
        End If
        
    End If
    If Opt_Detalle_Resumen And Txtcod_Fabrica = "001" Then
    
        strSQL = "rh_sm_muestra_planilla_Detallada_gerencia '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'"
        SQL = "rh_sm_muestra_Conceptos_Planilla_gerencia '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','1','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'"
    End If
    If Opt_Detalle_Resumen And Txtcod_Fabrica = "002" Then
        MsgBox "Formato Solo Para Cotton Bell ", vbDefault, "Sistema de Planillas"
        Exit Sub
    
    End If
    
    If Opt_Ministerio Then
          strSQL = "rh_sm_muestra_planilla_Oficial '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & SANO & "','" & SMES & "','" & Left(Txt_CorrePlanilla, 2) & "'"
    End If
   
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If Opt_Ministerio Then
            GridEX1.Columns("Trabajador").Width = 2500
            GridEX1.Columns("Trabajador").Caption = "Trabajador"
            GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter
    Else
   
        GridEX1.Columns("Apellido_paterno").Width = 1500
        GridEX1.Columns("Apellido_paterno").Caption = "Apell Paterno"
        GridEX1.Columns("Apellido_paterno").HeaderAlignment = jgexAlignCenter
    
    
        GridEX1.Columns("apellido_materno").Width = 1500
        GridEX1.Columns("apellido_materno").Caption = "Apell Materno"
        GridEX1.Columns("apellido_materno").HeaderAlignment = jgexAlignCenter
    
        GridEX1.Columns("nombre_trabajador").Width = 1500
        GridEX1.Columns("nombre_trabajador").Caption = "Nombre"
        GridEX1.Columns("nombre_trabajador").HeaderAlignment = jgexAlignCenter
    End If
  
    GridEX1.Columns("Tip_Trabajador").Width = 500
    GridEX1.Columns("Tip_Trabajador").Caption = "Tipo"
    GridEX1.Columns("Tip_Trabajador").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Cod_Trabajador").Width = 800
    GridEX1.Columns("Cod_Trabajador").Caption = "Codigo"
    GridEX1.Columns("Cod_Trabajador").HeaderAlignment = jgexAlignCenter
    
'    GridEX1.Columns("Cod_CenCost").Width = 0
'    GridEX1.Columns("Tip_Concepto").Width = 0
 
    
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim SMES As String
Dim SFECHA As String

    Set oo = CreateObject("excel.application")
   
   If Opt_Detallada Then
    oo.Workbooks.Open App.Path & "\Rh_Planilla_Detallada.XLT"
   End If
   If Opt_Detalle_Resumen And Txt_Tipo = "O" Then
    oo.Workbooks.Open App.Path & "\Rh_Planilla_Detallada_Gerencia.XLT"
   End If
   If Opt_Detalle_Resumen And Txt_Tipo = "E" Then
        MsgBox "Falta Formato"
   End If
   If Opt_Ministerio And Txt_Tipo = "O" Then
    oo.Workbooks.Open App.Path & "\Rh_Planilla_Oficial.XLT"
   End If
   
   If Opt_Ministerio And Txt_Tipo = "E" Then
    oo.Workbooks.Open App.Path & "\Rh_Planilla_Oficial.XLT"
   End If
   
    If Txt_Tipo = "O" And (Left(Txt_CorrePlanilla, 2) = "04" Or Left(Txt_CorrePlanilla, 2) = "03" Or Left(Txt_CorrePlanilla, 2) = "09") Then
        SMES = txtSemana
        SFECHA = lblFecha
        dtpAnoMes = "01/01/" & txtAnhioSem.Text
    Else
        SMES = Format(dtpAnoMes, "mm")
        SFECHA = ""
    End If
      
    oo.Visible = True
    oo.DisplayAlerts = False
    If Opt_Ministerio Then
        oo.Run "REPORTE", SQL, GridEX1.ADORecordset, Txt_Planilla, Format(dtpAnoMes, "yyyy") + "-" + SMES, Left(Txt_CorrePlanilla, 2), SFECHA, Txtcod_Fabrica, DtFecha, cCONNECT
    Else
        oo.Run "REPORTE", SQL, GridEX1.ADORecordset, Txt_Planilla, Format(dtpAnoMes, "yyyy") + "-" + SMES, Left(Txt_CorrePlanilla, 2), SFECHA, Txtcod_Fabrica, cCONNECT, TxtNom_Fabrica.Text
    End If
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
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
    If Txtcod_Fabrica <> "" Then
        Txt_Tipo.SetFocus
        If Txtcod_Fabrica = "001" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
        End If
    End If
End If
End Sub
Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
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
            If iRows = 1 And opcion = 1 And _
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


Public Sub BUSCAPLANILLA()
Dim SANO As String
Dim SMES As String

If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
    SANO = txtAnhioSem
    SMES = txtSemana
Else
    SANO = Format(dtpAnoMes, "yyyy")
    SMES = Format(dtpAnoMes, "mm")
    
End If

On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
       oTipo.sQuery = "RH_Sm_Muestra_Planillas '" & Txtcod_Fabrica.Text & "', '" & Txt_Tipo & "','" & SANO & "','" & SMES & "'"
       oTipo.Cargar_Datos
       oTipo.Show 1
       If Codigo <> "" Then
          Me.Txt_CorrePlanilla.Tag = Trim(Codigo)
          Me.Txt_CorrePlanilla = Trim(Descripcion)
       End If
         Set oTipo = Nothing
         Set rs = Nothing
    Codigo = ""
    Descripcion = ""
    FunctButt1.SetFocus
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub REPORTE_RESUMEN()
 On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    strSQL = "EXEC RH_SM_MUESTRA_PLANILLA_DETALLADA_RESUMEN '" & Txtcod_Fabrica & _
                                                         "','" & Txt_Tipo & _
                                                         "','" & SANO & _
                                                         "','" & SMES & _
                                                         "','" & Left(Txt_CorrePlanilla, 2) & _
                                                         "'," & CStr(Val(Txt_CorrePlanilla.Tag))
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptPlanillaDetalladaResumen.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    Dim sFabrica As String
    Dim sClasePlanilla As String
    Dim sTipoPlanilla As String
    Dim snumcorre As String
    Dim ssemana As String
    
    sFabrica = UCase(Trim(TxtNom_Fabrica)) & " [" & Txtcod_Fabrica & "]"
    sClasePlanilla = UCase(Trim(Txt_CorrePlanilla.Text))
    sTipoPlanilla = UCase(Trim(Txt_Planilla.Text)) & " [" & UCase(Trim(Txt_Tipo.Text)) & "]"
    snumcorre = CStr(Val(Txt_CorrePlanilla.Tag))
    ssemana = txtSemana & " [" & lblFecha.Caption & "]"
    oo.Run "reporte", sRutaLogo, oRs, sFabrica, sClasePlanilla, sTipoPlanilla, txtAnhioSem, ssemana, snumcorre
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

