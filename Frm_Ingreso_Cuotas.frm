VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Ingreso_Cuotas 
   Caption         =   "Ingreso De Cuotas"
   ClientHeight    =   5430
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7950
   LinkTopic       =   "Form1"
   ScaleHeight     =   5430
   ScaleWidth      =   7950
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2640
      TabIndex        =   4
      Top             =   4920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Ingreso_Cuotas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4815
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7815
      Begin VB.ComboBox Cbo_Clase 
         Height          =   315
         Left            =   1800
         TabIndex        =   16
         Top             =   3240
         Width           =   2415
      End
      Begin VB.TextBox Txt_Sec 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Height          =   495
         Left            =   5760
         TabIndex        =   15
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox Txt_Observaciones 
         Height          =   855
         Left            =   1800
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   3720
         Width           =   4575
      End
      Begin VB.ComboBox Cbo_Tipopago 
         Height          =   315
         Left            =   1800
         TabIndex        =   2
         Top             =   1800
         Width           =   2295
      End
      Begin VB.TextBox Txt_Monto 
         Height          =   285
         Left            =   1800
         TabIndex        =   1
         Top             =   1440
         Width           =   1455
      End
      Begin VB.TextBox Txt_Cuota 
         Height          =   285
         Left            =   1800
         TabIndex        =   10
         Top             =   1080
         Width           =   615
      End
      Begin VB.TextBox Txt_Apellidos_Nombres 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   300
         Left            =   1800
         TabIndex        =   8
         Top             =   720
         Width           =   3015
      End
      Begin VB.TextBox Txt_Codigo 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   300
         Left            =   1800
         TabIndex        =   6
         Top             =   360
         Width           =   735
      End
      Begin VB.Frame fra_ano 
         Height          =   855
         Left            =   120
         TabIndex        =   24
         Top             =   2160
         Width           =   7455
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   1200
            TabIndex        =   26
            Top             =   360
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "MMMM yyyy"
            Format          =   89849859
            CurrentDate     =   38763
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes"
            Height          =   195
            Left            =   240
            TabIndex        =   25
            Top             =   360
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
         Height          =   825
         Left            =   120
         TabIndex        =   18
         Top             =   2160
         Width           =   7485
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   765
            TabIndex        =   20
            Top             =   225
            Width           =   690
         End
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2640
            TabIndex        =   19
            Top             =   240
            Width           =   750
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   285
            TabIndex        =   23
            Top             =   285
            Width           =   330
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1845
            TabIndex        =   22
            Top             =   285
            Width           =   675
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3600
            TabIndex        =   21
            Top             =   240
            Width           =   3225
         End
      End
      Begin MSComCtl2.DTPicker DTPano 
         Height          =   300
         Left            =   6120
         TabIndex        =   27
         Top             =   1800
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   89849859
         CurrentDate     =   38779
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Periodo Vacacional"
         Height          =   195
         Left            =   4560
         TabIndex        =   28
         Top             =   1800
         Width           =   1380
      End
      Begin VB.Label Label10 
         Caption         =   "Clase Planilla"
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   3240
         Width           =   975
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Sec"
         Height          =   195
         Left            =   5400
         TabIndex        =   14
         Top             =   360
         Width           =   285
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Observaciones"
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   3720
         Width           =   1065
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Pago"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Monto"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1440
         Width           =   450
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cuota"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   420
      End
      Begin VB.Label Label2 
         Caption         =   "Apellidos y Nombres"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   720
         Width           =   1425
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   495
      End
   End
End
Attribute VB_Name = "Frm_Ingreso_Cuotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Saccion As String
Public stipo_trabajador As String
Public scod_trabajador As String
Public scod_fabrica As String
Public scod_Tipo As String
Public ssec As String

Private Sub Cbo_Clase_KeyPress(KeyAscii As Integer)
    If KeyCode = 13 Then
        KeyAscii = 0
        Txt_Observaciones.SetFocus
    End If
End Sub

Private Sub Cbo_Tipopago_Click()
    If Trim(Left(Cbo_Tipopago, 3)) = "03" Then
        DTPano.Visible = True
        Label7.Visible = True
    Else
        DTPano.Visible = False
        Label7.Visible = False
    End If
End Sub

Private Sub Cbo_Tipopago_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If fraSemana.Visible = True Then txtAnhioSem.SetFocus
        If fra_ano.Visible = True Then DTPicker1.SetFocus
    End If
End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        KeyAscii = 0
        Cbo_Clase.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Fill_TipoPago
    Fillclase
    DTPicker1.Value = Date
End Sub

Private Sub Fill_TipoPago()
Dim rstAux As ADODB.Recordset
    strSQL = "select Cod_Tipo_Pago,Descripcion from Rh_Tipo_Pago_Planilla_Prestamo"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Tipopago.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Tipopago.AddItem !Cod_Tipo_Pago & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Tipopago.ListCount > 0 Then Cbo_Tipopago.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub Txt_Monto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(Txt_Monto, KeyAscii, True, 2)
    End If
End Sub

Private Sub Txt_Observaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Sub Grabar()
Dim sRows As Integer
Dim SMES As String
Dim SANO As String, svacaciones As String
On Error GoTo hand

If Txt_Monto = "" Then Txt_Monto = 0

SANO = Format(DTPicker1, "yyyy")
SMES = Format(DTPicker1, "mm")

If scod_fabrica = "001" And UCase(stipo_trabajador) = "O" Then
    SMES = txtSemana
    SANO = txtAnhioSem
End If

If Left(Cbo_Tipopago, 2) = "03" Then
    svacaciones = Format(DTPano, "yyyy")
Else
    svacaciones = ""
End If

strSQL = "EXEC Rh_Up_Prestamo_Personal_Detalle '" & Saccion & "','" & _
                                                    scod_fabrica & "','" & _
                                                    UCase(stipo_trabajador) & "','" & _
                                                    scod_trabajador & "','" & _
                                                    ssec & "','" & _
                                                    Txt_Cuota & "','" & _
                                                    Left(Cbo_Tipopago, 2) & "','" & _
                                                    SANO & "','" & _
                                                    SMES & "','" & _
                                                    Txt_Monto & "','" & _
                                                    Txt_Observaciones & "','" & _
                                                    Left(Cbo_Clase, 2) & "','','" & _
                                                    svacaciones & "','" & _
                                                    vusu & "'"

Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "Graba Cuota"
End Sub

Private Sub Fillclase()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Cod_Clase_Planilla,Descripcion_Clase_Planilla from Rh_Clases_Planilla"
             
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

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAnhioSem.Text) <> "" Then Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
        Cbo_Clase.SetFocus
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
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
End Sub
