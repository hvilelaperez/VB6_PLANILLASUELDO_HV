VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_IngPlanillaExtra 
   Caption         =   "Generacion De Planilla"
   ClientHeight    =   5490
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7800
   LinkTopic       =   "Form2"
   ScaleHeight     =   5490
   ScaleWidth      =   7800
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   4905
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   7725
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
         Height          =   735
         Left            =   150
         TabIndex        =   7
         Top             =   180
         Width           =   7335
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2640
            TabIndex        =   2
            Top             =   225
            Width           =   750
         End
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   765
            TabIndex        =   1
            Top             =   240
            Width           =   690
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3600
            TabIndex        =   10
            Top             =   240
            Width           =   3225
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "SEMANA"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   1845
            TabIndex        =   9
            Top             =   285
            Width           =   645
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "AÑO"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   285
            TabIndex        =   8
            Top             =   285
            Width           =   345
         End
      End
      Begin VB.Frame FraAnomes 
         Height          =   735
         Left            =   150
         TabIndex        =   11
         Top             =   180
         Width           =   7335
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   1110
            TabIndex        =   12
            Top             =   240
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   529
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "MMM yyyy"
            Format          =   106889219
            CurrentDate     =   38766
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "AÑO-MES"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   210
            TabIndex        =   13
            Top             =   300
            Width           =   705
         End
      End
      Begin VB.TextBox Txt_Observaciones 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2415
         Left            =   150
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   6
         Top             =   2220
         Width           =   7335
      End
      Begin VB.ComboBox Cbo_Clase 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   150
         TabIndex        =   5
         Top             =   1260
         Width           =   7335
      End
      Begin VB.CheckBox chksubsidios 
         Caption         =   "Incluye Subsidios"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   150
         TabIndex        =   4
         Top             =   1620
         Value           =   1  'Checked
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Observaciones"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   150
         TabIndex        =   15
         Top             =   1980
         Width           =   1260
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   150
         TabIndex        =   14
         Top             =   1020
         Width           =   1140
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5070
      TabIndex        =   0
      Top             =   4920
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   900
      Custom          =   $"Frm_IngPlanillaExtra.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   490
      ControlSeparator=   10
   End
End
Attribute VB_Name = "Frm_IngPlanillaExtra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Saccion As String
Public sTipo As String
Public scod_fabrica As String

Private Sub Cbo_Clase_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        KeyAscii = 0
        Txt_Observaciones.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Call Fillclase
    DTPicker1.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR": Call Grabar
        Case "CANCELAR": Unload Me
    End Select
End Sub


Private Sub Fillclase()
    Dim rstAux As ADODB.Recordset
   
    strSQL = "RH_MUESTRA_Clases_Planilla_Excepcion '" & sTipo & "' "
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Clase.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Clase.AddItem !cod_clase_planilla & " - " & !Descripcion_Clase_Planilla
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Clase.ListCount > 0 Then Cbo_Clase.ListIndex = 0
    Set rstAux = Nothing
End Sub


Private Sub Txt_Observaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub


Sub Grabar()
    Dim sRows As Integer
    
    On Error GoTo hand
    
    Dim SANO As String
    Dim SMES As String
    Dim ssemana As String
    Dim SOPC As String
    
    If scod_fabrica = "001" Then
        If UCase(sTipo) = "O" Then
            SMES = ""
            SANO = txtAnhioSem
            ssemana = txtSemana
        Else
            SMES = Format(DTPicker1, "mm")
            SANO = Format(DTPicker1, "yyyy")
            ssemana = ""
        End If
    End If
    
    strSQL = "EXEC Rh_Up_Genera_Planilla_Excepcion   '" & Saccion & _
                                                "','" & scod_fabrica & _
                                                "','" & sTipo & _
                                                "','" & SANO & _
                                                "','" & SMES & _
                                                "','" & Left(Cbo_Clase, 2) & _
                                                "','" & Txt_Observaciones & _
                                                "','" & vusu & _
                                                "','" & ComputerName & _
                                                "','" & ssemana & _
                                                "','" & SOPC & "'"
        
    Call ExecuteSQL(cCONNECT, strSQL)
    Unload Me
              
Exit Sub
hand:
    ErrorHandler err, "Generacion Planilla"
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
                    If codigo <> "" Then
                        Me.txtSemana.Text = Trim(codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
End Sub

