VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmModificarDatosPersonales 
   Caption         =   "Modificar Datos Personales"
   ClientHeight    =   4935
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   ScaleHeight     =   4935
   ScaleWidth      =   12015
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   4215
      Left            =   120
      TabIndex        =   22
      Top             =   0
      Width           =   11775
      Begin VB.Frame frmParNoDire 
         Height          =   855
         Left            =   2280
         TabIndex        =   40
         Top             =   2160
         Width           =   9375
         Begin VB.TextBox Txt_DesAreaTraPar2 
            Height          =   285
            Left            =   6600
            TabIndex        =   16
            Top             =   480
            Width           =   2655
         End
         Begin VB.TextBox txtNombrePar2 
            Height          =   285
            Left            =   600
            TabIndex        =   14
            Top             =   480
            Width           =   2535
         End
         Begin VB.TextBox txtParentescoPar2 
            Height          =   285
            Left            =   4200
            TabIndex        =   15
            Top             =   480
            Width           =   1215
         End
         Begin VB.TextBox Txt_DesAreaTraPar1 
            Height          =   285
            Left            =   6600
            TabIndex        =   13
            Top             =   120
            Width           =   2655
         End
         Begin VB.TextBox txtParentescoPar1 
            Height          =   285
            Left            =   4200
            TabIndex        =   12
            Top             =   120
            Width           =   1215
         End
         Begin VB.TextBox txtNombrePar1 
            Height          =   285
            Left            =   600
            TabIndex        =   11
            Top             =   120
            Width           =   2535
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Area Trabajo :"
            Height          =   195
            Left            =   5520
            TabIndex        =   46
            Top             =   480
            Width           =   1005
         End
         Begin VB.Label Label17 
            Caption         =   "Nom. :"
            Height          =   255
            Left            =   120
            TabIndex        =   45
            Top             =   480
            Width           =   975
         End
         Begin VB.Label Label16 
            Caption         =   "Parentesco :"
            Height          =   255
            Left            =   3240
            TabIndex        =   44
            Top             =   480
            Width           =   975
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Area Trabajo :"
            Height          =   195
            Left            =   5520
            TabIndex        =   43
            Top             =   120
            Width           =   1005
         End
         Begin VB.Label Label14 
            Caption         =   "Parentesco :"
            Height          =   255
            Left            =   3240
            TabIndex        =   42
            Top             =   120
            Width           =   975
         End
         Begin VB.Label Label13 
            Caption         =   "Nom. :"
            Height          =   255
            Left            =   120
            TabIndex        =   41
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.CheckBox chkParNoDire 
         Caption         =   "Parientes No Directos en la Empresa"
         Height          =   495
         Left            =   360
         TabIndex        =   10
         Top             =   2400
         Width           =   1935
      End
      Begin VB.CheckBox chkBrevete 
         Caption         =   "Brevete"
         Height          =   255
         Left            =   360
         TabIndex        =   6
         Top             =   1800
         Width           =   1575
      End
      Begin VB.CheckBox chkServicioMilitar 
         Caption         =   "Servicio Militar"
         Height          =   255
         Left            =   360
         TabIndex        =   2
         Top             =   1080
         Width           =   1695
      End
      Begin VB.Frame frmBrevete 
         Caption         =   "Brevete"
         Height          =   590
         Left            =   2280
         TabIndex        =   36
         Top             =   1580
         Width           =   9375
         Begin VB.TextBox txtNroBrevete 
            Height          =   285
            Left            =   1320
            TabIndex        =   7
            Top             =   200
            Width           =   1815
         End
         Begin VB.TextBox txtCategoriaBrevete 
            Height          =   285
            Left            =   4560
            TabIndex        =   8
            Top             =   200
            Width           =   1455
         End
         Begin MSComCtl2.DTPicker dtpFecVigenciaBrevete 
            Height          =   315
            Left            =   7680
            TabIndex        =   9
            Top             =   195
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   64094209
            CurrentDate     =   39288
         End
         Begin VB.Label Label6 
            Caption         =   "Nro de Brevete :"
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label7 
            Caption         =   "Cartegoria :"
            Height          =   255
            Left            =   3360
            TabIndex        =   38
            Top             =   240
            Width           =   855
         End
         Begin VB.Label F 
            Caption         =   "FecVigencia :"
            Height          =   255
            Left            =   6360
            TabIndex        =   37
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame frmServicioMilitar 
         Caption         =   "Servicio Militar"
         Height          =   590
         Left            =   2280
         TabIndex        =   32
         Top             =   960
         Width           =   9375
         Begin VB.TextBox txtInstitucion 
            Height          =   285
            Left            =   1080
            TabIndex        =   3
            Top             =   200
            Width           =   2295
         End
         Begin VB.TextBox txtUnidadBatallon 
            Height          =   285
            Left            =   4680
            TabIndex        =   4
            Top             =   200
            Width           =   1455
         End
         Begin VB.TextBox txtClaseObtenida 
            Height          =   285
            Left            =   7560
            TabIndex        =   5
            Top             =   200
            Width           =   1695
         End
         Begin VB.Label Label3 
            Caption         =   "Institucion :"
            Height          =   255
            Left            =   240
            TabIndex        =   35
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label4 
            Caption         =   "Unid. Batallon :"
            Height          =   255
            Left            =   3480
            TabIndex        =   34
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label Label5 
            Caption         =   "Clase Obtenida :"
            Height          =   255
            Left            =   6240
            TabIndex        =   33
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Tallas"
         Height          =   615
         Left            =   360
         TabIndex        =   27
         Top             =   3480
         Width           =   6975
         Begin VB.TextBox txtTallaZapatos 
            Height          =   285
            Left            =   5520
            TabIndex        =   21
            Top             =   200
            Width           =   1215
         End
         Begin VB.TextBox txtTallaPantalon 
            Height          =   285
            Left            =   3720
            TabIndex        =   20
            Top             =   200
            Width           =   615
         End
         Begin VB.TextBox txtTallaCamisa 
            Height          =   285
            Left            =   1200
            TabIndex        =   19
            Top             =   200
            Width           =   1215
         End
         Begin VB.Label Label12 
            Caption         =   "Zapatos :"
            Height          =   255
            Left            =   4680
            TabIndex        =   30
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label11 
            Caption         =   "Pantalon :"
            Height          =   255
            Left            =   2880
            TabIndex        =   29
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label10 
            Caption         =   "Camisa :"
            Height          =   255
            Left            =   240
            TabIndex        =   28
            Top             =   240
            Width           =   735
         End
      End
      Begin VB.TextBox txtGrupoSanguineo 
         Height          =   285
         Left            =   4320
         TabIndex        =   18
         Top             =   3120
         Width           =   1815
      End
      Begin VB.TextBox txtCasillero 
         Height          =   285
         Left            =   1440
         TabIndex        =   17
         Top             =   3120
         Width           =   975
      End
      Begin VB.TextBox txtLibretaMilitar 
         Height          =   285
         Left            =   2160
         TabIndex        =   1
         Top             =   600
         Width           =   2535
      End
      Begin MSComCtl2.DTPicker dtpFecCadDni 
         Height          =   330
         Left            =   2160
         TabIndex        =   0
         Top             =   240
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   582
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   64094209
         CurrentDate     =   39288
      End
      Begin VB.Label Label9 
         Caption         =   "Grupo Sanguineo"
         Height          =   255
         Left            =   2760
         TabIndex        =   26
         Top             =   3120
         Width           =   1335
      End
      Begin VB.Label Label8 
         Caption         =   "Casillero :"
         Height          =   255
         Left            =   360
         TabIndex        =   25
         Top             =   3120
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Libreta Militar :"
         Height          =   255
         Left            =   360
         TabIndex        =   24
         Top             =   600
         Width           =   1935
      End
      Begin VB.Label Label1 
         Caption         =   "Fec. Caducidad DNI :"
         Height          =   255
         Left            =   360
         TabIndex        =   23
         Top             =   240
         Width           =   1695
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   120
      TabIndex        =   31
      Top             =   4320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmModificarDatosPersonales.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmModificarDatosPersonales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public cod_fabrica As String
Public Tip_Trabajador As String
Public Cod_trabajador As String
Dim flgServicioMilitar As String
Dim flgBrevete As String
Dim flgParNoDirecEmpresa As String




    


Private Sub chkParNoDire_Click()
Me.txtNombrePar1 = ""
Me.txtParentescoPar1 = ""
Me.Txt_DesAreaTraPar1 = ""

Me.txtNombrePar2 = ""
Me.txtParentescoPar2 = ""
Me.Txt_DesAreaTraPar2 = ""


If Me.chkParNoDire.Value = 0 Then
    Me.frmParNoDire.Visible = False
    flgParNoDirecEmpresa = "N"
Else
    Me.frmParNoDire.Visible = True
    flgParNoDirecEmpresa = "S"
End If
End Sub


Private Sub chkBrevete_Click()
Me.txtNroBrevete = ""
Me.txtCategoriaBrevete = ""
Me.dtpFecVigenciaBrevete = ""
If Me.chkBrevete.Value = 0 Then
    Me.frmBrevete.Visible = False
    flgBrevete = "N"
Else
    Me.frmBrevete.Visible = True
    flgBrevete = "S"
End If
End Sub

Private Sub chkBrevete_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtNroBrevete.SetFocus
        SelectionText Me.txtNroBrevete
    End If
End Sub



Private Sub chkParNoDire_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtNombrePar1.SetFocus
        SelectionText Me.txtNombrePar1
    End If
End Sub

Private Sub chkServicioMilitar_Click()

Me.txtInstitucion = ""
Me.txtUnidadBatallon = ""
Me.txtClaseObtenida = ""
If Me.chkServicioMilitar.Value = 0 Then
    Me.frmServicioMilitar.Visible = False
    flgServicioMilitar = "N"
Else
    Me.frmServicioMilitar.Visible = True
    flgServicioMilitar = "S"
End If
End Sub

Private Sub chkServicioMilitar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtInstitucion.SetFocus
        SelectionText Me.txtInstitucion
    End If
End Sub



Private Sub dtpFecCadDni_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
    Me.txtLibretaMilitar.SetFocus
   End If
End Sub

Private Sub Form_Load()
    Me.chkBrevete.Value = 0
    Me.chkServicioMilitar = 0
    Me.frmBrevete.Visible = False
    Me.frmServicioMilitar.Visible = False
    Me.frmParNoDire.Visible = False
    Me.dtpFecVigenciaBrevete = Date
    Me.dtpFecCadDni = Null
    Me.dtpFecVigenciaBrevete = Null
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GRABAR"
        Salvar_Datos
        'Unload Me
    Case "SALIR"
        Unload Me
End Select
End Sub

Sub Salvar_Datos()
    On Error GoTo Salvar_DatosErr
    Dim sCod_FabricaA As String
    
    If Me.chkServicioMilitar = 1 Then
       If Me.txtInstitucion = "" Then
       MsgBox "Si Hizo Servicio Militar Debe LLenar al Menos la Institucion.", vbCritical, "Mensaje"
       Me.txtInstitucion.SetFocus
       Exit Sub
       End If
    End If
    If Me.chkBrevete = 1 Then
       If Me.txtNroBrevete = "" Then
       MsgBox "Si tiene Brevete Debe Lenar al Menos El Nro de Brevete.", vbCritical, "Mensaje"
       Me.txtNroBrevete.SetFocus
       Exit Sub
       End If
    End If
    If Me.chkParNoDire = 1 Then
       If Me.txtNombrePar1 = "" Then
       MsgBox "Si tiene Parientes No Directos En la Empresa debe llenar al Menos Un Nombre", vbCritical, "Mensaje"
       Me.txtNombrePar1.SetFocus
       Exit Sub
       End If
    End If
    
    
    Screen.MousePointer = vbHourglass
''''''''''''''''''''

        strSQL = "EXEC rh_Actualiza_Datos_Adicionales_Trabajador '" & _
        "1" & "','" & _
        cod_fabrica & "','" & Tip_Trabajador & "','" & Cod_trabajador & "'," & _
        IIf(IsNull(dtpFecCadDni), "null", "'" & dtpFecCadDni & "'") & ",'" & _
        txtLibretaMilitar & "','" & flgServicioMilitar & "','" & txtInstitucion & "','" & _
        txtUnidadBatallon & "','" & txtClaseObtenida & "','" & flgBrevete & "','" & txtNroBrevete & "','" & _
        txtCategoriaBrevete & "'," & _
        IIf(IsNull(dtpFecVigenciaBrevete), "null", "'" & dtpFecVigenciaBrevete & "'") & ",'" & _
        txtCasillero & "','" & txtGrupoSanguineo & "','" & txtTallaCamisa & "','" & txtTallaPantalon & "','" & _
        txtTallaZapatos & "','" & _
        "N" & "','" & "N" & "','" & "N" & "','" & "N" & "','" & "N" & "','" & "N" & "','" & "N" & "','" & _
        "N" & "','" & "N" & "','" & "N" & "','" & "N" & "','" & "N" & "','" & _
        flgParNoDirecEmpresa & "','" & _
        Me.txtNombrePar1 & "','" & _
        Me.txtParentescoPar1 & "','" & _
        Me.Txt_DesAreaTraPar1 & "','" & _
        Me.txtNombrePar2 & "','" & _
        Me.txtParentescoPar2 & "','" & _
        Me.Txt_DesAreaTraPar2 & "'"


        
        ExecuteCommandSQL cCONNECT, strSQL

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        Unload Me
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub

Private Sub Txt_DesAreaTraPar1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtNombrePar2.SetFocus
        SelectionText Me.txtCasillero
    End If
End Sub

Private Sub Txt_DesAreaTraPar2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtCasillero.SetFocus
        SelectionText Me.txtCasillero
    End If
End Sub

Private Sub txtCasillero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtGrupoSanguineo.SetFocus
    End If
End Sub

Private Sub txtCategoriaBrevete_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.dtpFecVigenciaBrevete.SetFocus
    End If
End Sub

Private Sub txtClaseObtenida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.chkBrevete.SetFocus
        'SelectionText Me.chkBrevete
    End If
End Sub

Private Sub txtGrupoSanguineo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtTallaCamisa.SetFocus
        SelectionText Me.txtTallaCamisa
    End If
End Sub

Private Sub txtInstitucion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtUnidadBatallon.SetFocus
        SelectionText Me.txtUnidadBatallon
    End If
End Sub

Private Sub txtLibretaMilitar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.chkServicioMilitar.SetFocus
    End If
End Sub

Private Sub txtNombrePar1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtParentescoPar1.SetFocus
        SelectionText Me.txtParentescoPar1
    End If
End Sub

Private Sub txtNombrePar2_keyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtParentescoPar2.SetFocus
        SelectionText Me.txtParentescoPar2
    End If
End Sub

Private Sub txtNroBrevete_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtCategoriaBrevete.SetFocus
    End If
End Sub

Private Sub txtParentescoPar1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.Txt_DesAreaTraPar1.SetFocus
        SelectionText Me.Txt_DesAreaTraPar1
    End If
End Sub

Private Sub txtParentescoPar2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.Txt_DesAreaTraPar2.SetFocus
        SelectionText Me.Txt_DesAreaTraPar2
    End If
End Sub

Private Sub txtTallaCamisa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtTallaPantalon.SetFocus
        SelectionText Me.txtTallaPantalon
    End If
End Sub

Private Sub txtTallaPantalon_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtTallaZapatos.SetFocus
        SelectionText Me.txtTallaZapatos
    End If
End Sub

Private Sub txtTallaZapatos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.FunctButt1.SetFocus
    End If
End Sub

Private Sub txtUnidadBatallon_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtClaseObtenida.SetFocus
        SelectionText Me.txtClaseObtenida
    End If
End Sub
