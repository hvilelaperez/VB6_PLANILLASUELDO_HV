VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmImpFotocheck 
   Caption         =   "Imprimir Fotocheck"
   ClientHeight    =   9015
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9015
   ScaleWidth      =   10710
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraDuplicado 
      Caption         =   "Periodo de Descuento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1635
      Left            =   5130
      TabIndex        =   22
      Top             =   6630
      Visible         =   0   'False
      Width           =   5205
      Begin VB.CommandButton cmdImprime 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   4170
         Picture         =   "FrmImpFotocheck.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   750
         Width           =   855
      End
      Begin VB.CommandButton cmdCerrar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000006&
         Caption         =   "X"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4770
         TabIndex        =   27
         Top             =   120
         Width           =   375
      End
      Begin VB.TextBox txtSemana 
         Height          =   285
         Left            =   1050
         TabIndex        =   25
         Top             =   1170
         Width           =   675
      End
      Begin MSComCtl2.DTPicker dtpAnio 
         Height          =   315
         Left            =   1050
         TabIndex        =   30
         Top             =   360
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   122814467
         CurrentDate     =   42772
      End
      Begin MSComCtl2.DTPicker dtpMes 
         Height          =   315
         Left            =   1050
         TabIndex        =   31
         Top             =   780
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM"
         Format          =   122814467
         CurrentDate     =   42772
      End
      Begin VB.Label lblFecha 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   270
         Left            =   1740
         TabIndex        =   29
         Top             =   1170
         Width           =   2235
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Semana:"
         Height          =   195
         Left            =   270
         TabIndex        =   28
         Top             =   1200
         Width           =   630
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Mes:"
         Height          =   195
         Left            =   270
         TabIndex        =   24
         Top             =   840
         Width           =   345
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   270
         TabIndex        =   23
         Top             =   420
         Width           =   330
      End
   End
   Begin VB.Frame Frm2 
      Caption         =   "Trabajador"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   10605
      Begin VB.TextBox txtDni 
         Height          =   285
         Left            =   1800
         TabIndex        =   3
         Top             =   1290
         Width           =   1890
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   945
         Left            =   7920
         Picture         =   "FrmImpFotocheck.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   630
         Width           =   975
      End
      Begin VB.TextBox TxtCod_Planta 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1800
         TabIndex        =   4
         Top             =   1620
         Width           =   585
      End
      Begin VB.TextBox TxtDes_Planta 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2400
         TabIndex        =   19
         Top             =   1620
         Width           =   2730
      End
      Begin VB.TextBox Txt_Planilla 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2430
         TabIndex        =   13
         Top             =   630
         Width           =   2715
      End
      Begin VB.TextBox Txt_Tipo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1800
         MaxLength       =   1
         TabIndex        =   1
         Top             =   630
         Width           =   585
      End
      Begin VB.TextBox txtCod_Fabrica 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1800
         TabIndex        =   0
         Top             =   300
         Width           =   600
      End
      Begin VB.TextBox txtNom_Fabrica 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2400
         TabIndex        =   12
         Top             =   300
         Width           =   2715
      End
      Begin VB.TextBox txtCod_Trabajador 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1800
         TabIndex        =   2
         Top             =   960
         Width           =   585
      End
      Begin VB.TextBox txtNom_Trabajador 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2385
         TabIndex        =   11
         Top             =   960
         Width           =   4215
      End
      Begin GridEX20.GridEX GridArea 
         Height          =   1245
         Left            =   1800
         TabIndex        =   6
         Top             =   2010
         Width           =   3825
         _ExtentX        =   6747
         _ExtentY        =   2196
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         BackColorBkg    =   -2147483624
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "FrmImpFotocheck.frx":18A8
         FormatStyle(2)  =   "FrmImpFotocheck.frx":19E0
         FormatStyle(3)  =   "FrmImpFotocheck.frx":1A90
         FormatStyle(4)  =   "FrmImpFotocheck.frx":1B44
         FormatStyle(5)  =   "FrmImpFotocheck.frx":1C1C
         FormatStyle(6)  =   "FrmImpFotocheck.frx":1CD4
         FormatStyle(7)  =   "FrmImpFotocheck.frx":1DB4
         ImageCount      =   0
         PrinterProperties=   "FrmImpFotocheck.frx":1DD4
      End
      Begin GridEX20.GridEX GridSede 
         Height          =   1245
         Left            =   6570
         TabIndex        =   7
         Top             =   1980
         Width           =   3825
         _ExtentX        =   6747
         _ExtentY        =   2196
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         BackColorBkg    =   -2147483624
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "FrmImpFotocheck.frx":1FAC
         FormatStyle(2)  =   "FrmImpFotocheck.frx":20E4
         FormatStyle(3)  =   "FrmImpFotocheck.frx":2194
         FormatStyle(4)  =   "FrmImpFotocheck.frx":2248
         FormatStyle(5)  =   "FrmImpFotocheck.frx":2320
         FormatStyle(6)  =   "FrmImpFotocheck.frx":23D8
         FormatStyle(7)  =   "FrmImpFotocheck.frx":24B8
         ImageCount      =   0
         PrinterProperties=   "FrmImpFotocheck.frx":24D8
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Sede:"
         Height          =   195
         Left            =   5880
         TabIndex        =   32
         Top             =   2070
         Width           =   420
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Doc. Identidad:"
         Height          =   195
         Left            =   270
         TabIndex        =   21
         Top             =   1320
         Width           =   1095
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Planta:"
         Height          =   195
         Left            =   270
         TabIndex        =   20
         Top             =   1650
         Width           =   495
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Area:"
         Height          =   195
         Left            =   270
         TabIndex        =   18
         Top             =   2040
         Width           =   375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador:"
         Height          =   195
         Left            =   270
         TabIndex        =   16
         Top             =   630
         Width           =   1170
      End
      Begin VB.Label Label7 
         Caption         =   "Empresa:"
         Height          =   255
         Left            =   300
         TabIndex        =   15
         Top             =   300
         Width           =   930
      End
      Begin VB.Label Label1 
         Caption         =   "Trabajador:"
         Height          =   315
         Left            =   270
         TabIndex        =   14
         Top             =   990
         Width           =   930
      End
   End
   Begin VB.CheckBox CheckTodas 
      Caption         =   "TODOS"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   210
      Left            =   180
      TabIndex        =   9
      Top             =   3480
      Width           =   885
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3540
      TabIndex        =   8
      Top             =   8430
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmImpFotocheck.frx":26B0
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4650
      Left            =   30
      TabIndex        =   17
      Top             =   3720
      Width           =   10620
      _ExtentX        =   18733
      _ExtentY        =   8202
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmImpFotocheck.frx":2796
      Column(2)       =   "FrmImpFotocheck.frx":285E
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmImpFotocheck.frx":2902
      FormatStyle(2)  =   "FrmImpFotocheck.frx":2A3A
      FormatStyle(3)  =   "FrmImpFotocheck.frx":2AEA
      FormatStyle(4)  =   "FrmImpFotocheck.frx":2B9E
      FormatStyle(5)  =   "FrmImpFotocheck.frx":2C76
      FormatStyle(6)  =   "FrmImpFotocheck.frx":2D2E
      FormatStyle(7)  =   "FrmImpFotocheck.frx":2E0E
      FormatStyle(8)  =   "FrmImpFotocheck.frx":2EBA
      ImageCount      =   0
      PrinterProperties=   "FrmImpFotocheck.frx":2F6A
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   60
      Top             =   30
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmImpFotocheck"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public Descripcion As String
Dim empresa, TipoEMP, strSQL As String
Dim stipo, sAreas As String, sSedes As String, sDuplicado As String
Dim sAno As String, sMes As String, sSemana As String

Private Sub Form_Load()
    BuscaFabrica (1)
    Area_Grilla
    Sedes_Grilla
    dtpAnio.Value = Date
    dtpMes.Value = Date
End Sub

Private Sub cmdBuscar_Click()
    stipo = "V"
    Call Seleccionados
    Call Seleccionados_Sede
    Call mostrar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            sDuplicado = "N"
            sAno = ""
            sMes = ""
            sSemana = ""
            Call Imprimir
            
        Case "DUPLICADO"
            FraDuplicado.Visible = True
            txtSemana.SetFocus
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub cmdImprime_Click()
    sDuplicado = "S"
    sAno = Year(dtpAnio)
    sMes = Format(Month(dtpAnio), "00")
    sSemana = Trim(txtSemana.Text)
    Call Imprimir
    
    FraDuplicado.Visible = False
    stipo = "V"
    sDuplicado = "N"
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub TxtCod_Planta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaPlanta (1)
          txtCod_Trabajador.SetFocus
    End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtCod_Fabrica.Text = "" Then MsgBox "Ingrese Código de Empresa", vbOKOnly + vbInformation, Me.Caption: txtCod_Fabrica.SetFocus: Exit Sub
        If Txt_Tipo.Text = "" Then MsgBox "Ingrese Tipo de Trabajador", vbOKOnly + vbInformation, Me.Caption: Txt_Tipo.SetFocus: Exit Sub
        Call BUSCATRABAJADOR(2)
        FunctButt1.SetFocus
    End If
End Sub

Private Sub TxtDes_Planta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaPlanta (2)
    End If
End Sub

Private Sub txtDni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdBuscar.SetFocus
    Else
        Call SoloNumeros(txtDni, KeyAscii, False, 0, 10)
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If txtCod_Fabrica <> "" Then
            Txt_Tipo.SetFocus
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
        Call SoloNumeros(txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    txtCod_Fabrica = Trim(txtCod_Fabrica)
    txtNom_Fabrica = Trim(txtNom_Fabrica)
    sField = txtCod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & txtCod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & txtNom_Fabrica & "%'"
    End Select
    
    txtCod_Fabrica = ""
    txtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_Fabrica = rstAux!Cod_Fabrica
            txtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                txtCod_Fabrica.Enabled = False
                txtNom_Fabrica.Enabled = False
            End If
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
Dim strSQL As String
On Error GoTo hand
    Select Case Tipo
        Case 1:
            strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE cod_fabrica = '" & txtCod_Fabrica.Text & "' and  Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "'"
            Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
            TipoEMP = Me.Txt_Tipo.Text
            Me.txtCod_Trabajador.SetFocus
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim Rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_fabrica = '" & txtCod_Fabrica.Text & "' and Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' ORDER BY Descripción"
            Else
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica = '" & txtCod_Fabrica.Text & "' ORDER BY Descripción"
            End If
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If codigo <> "" Then
                Me.Txt_Tipo = Trim(codigo)
                Me.Txt_Planilla = Trim(Descripcion)
                TipoEMP = Trim(codigo)
                Me.txtCod_Trabajador.SetFocus
            End If
            Set oTipo = Nothing
            Set Rs = Nothing
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
    Dim oTipo As New frmBusqGeneral3
    Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me

    If Tipo = 1 Then
        oTipo.sQuery = "select  cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TipoEMP & "' and cod_fabrica ='" & txtCod_Fabrica.Text & "'"
    ElseIf Tipo = 2 Then
        oTipo.sQuery = "select cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TipoEMP & "%' and cod_trabajador like '%" & txtCod_Trabajador.Text & "%' and cod_fabrica ='" & txtCod_Fabrica.Text & "'"
    Else
        oTipo.sQuery = "select cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(txtNom_Trabajador.Text) & "%'  and cod_fabrica ='" & txtCod_Fabrica.Text & "'"
    End If

    oTipo.Caption = "Buscar Trabajador"
    oTipo.Cargar_Datos

    oTipo.gexLista.Columns("Codigo").Width = 1000
    oTipo.gexLista.Columns("nombre").Width = 5000

    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
    End If

    If Trim(codigo) <> "" Then
        txtCod_Trabajador.Text = codigo
        txtNom_Trabajador.Text = Descripcion

        Descripcion = "": codigo = ""

    End If

    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BuscaPlanta(Tipo As Integer)
    Dim oTipo As New frmBusqGeneral3
    Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    oTipo.Caption = "Buscar Planta"
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Planta as Codigo, Des_Planta as Descripcion from rh_Planta where Cod_Planta like '%" & TxtCod_Planta & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Planta as Codigo, Des_Planta as Descripcion from rh_Planta where Des_Planta like '%" & TxtDes_Planta & "%' order by descripcion"
    End If
    
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(codigo) <> "" Then
        TxtCod_Planta.Text = codigo
        TxtDes_Planta.Text = Descripcion
        
        codigo = "": Descripcion = ""
    Else
        TxtCod_Planta.Text = ""
        TxtDes_Planta.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Year(dtpAnio) & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo <> 2 Then
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Year(dtpAnio) & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtSemana.Text = Trim(codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    AVANZA 13
End Sub

Sub mostrar()
On Error GoTo Fin
    strSQL = "RH_IMPRIMIR_FOTOCHECK_TRABAJADORES '" & stipo & "', '" & Trim(txtCod_Fabrica.Text) & "', '" & TipoEMP & "','" & Trim(txtCod_Trabajador.Text) & "', '" & Trim(TxtCod_Planta.Text) & "','" & sAreas & "','" & sSedes & "','" & Trim(txtDni.Text) & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.SetFocus
    CONFIGURA_GRILLA
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub CONFIGURA_GRILLA()
    GridEX1.Columns("Sel").ColumnType = jgexCheckBox
    GridEX1.Columns("Sel").Visible = True
    GridEX1.Columns("Sel").EditType = jgexEditCheckBox
    GridEX1.Columns("Sel").Width = 500
    
    GridEX1.Columns("Codigo").Width = 800
    GridEX1.Columns("Apellidos").Width = 2000
    GridEX1.Columns("Nombres").Width = 2000
    GridEX1.Columns("Dni").Width = 1000
    GridEX1.Columns("Planta").Width = 2000
    GridEX1.Columns("Area").Width = 2000
    
    GridEX1.Columns("Tip_Trabajador").Visible = False
    GridEX1.Columns("Cod_Trabajador").Visible = False
End Sub

Private Sub CheckTodas_Click()
    Dim Rs As New ADODB.Recordset
    Dim valor As Boolean
    Dim i As Long
    
    If GridEX1.RowCount < 1 Then Exit Sub
    If CheckTodas.Value = Checked Then
        valor = True
    Else
        valor = False
    End If
    
    GridEX1.Update
    Set Rs = GridEX1.ADORecordset
    Rs.MoveFirst
    Do While Not Rs.EOF
        Rs("Sel") = valor
        Rs.MoveNext
    Loop
    Rs.MoveFirst
    Rs.Update
    Set GridEX1.ADORecordset = Rs
    CONFIGURA_GRILLA
End Sub

Sub Area_Grilla()
On Error GoTo hand
    Dim SSQL As String
    
    SSQL = "EXEC RRHH_MUESTRA_AREA"
    Set GridArea.ADORecordset = CargarRecordSetDesconectado(SSQL, cCONNECT)
    Configurar_Grilla
    Exit Sub
hand:
ErrorHandler err, "CARGAR GRILLA"
End Sub

Sub Configurar_Grilla()
    With GridArea
        .Columns("Codigo").Visible = False
        .Columns("Descripcion").Width = 2850
    End With

    With GridArea.Columns("Sel")
        .TextAlignment = jgexAlignCenter
        .ColumnType = jgexCheckBox
        .EditType = jgexEditCheckBox
        .Width = 500
    End With
End Sub

Sub Seleccionados()
    Dim i As Integer, NroReg As Integer
    NroReg = GridArea.RowCount
    GridArea.MoveFirst
    
    sAreas = ""
    For i = 1 To NroReg
        If GridArea.Value(GridArea.Columns("SEL").Index) Then
            sAreas = Trim(sAreas) + "," + Trim(GridArea.Value(GridArea.Columns("Codigo").Index))
        End If
     
        GridArea.MoveNext
    Next i
    GridArea.MoveFirst
End Sub

Sub Sedes_Grilla()
On Error GoTo hand
    Dim SSQL As String
    
    SSQL = "EXEC RRHH_MUESTRA_SEDE"
    Set GridSede.ADORecordset = CargarRecordSetDesconectado(SSQL, cCONNECT)
    Configurar_Grilla_Sede
Exit Sub
hand:
ErrorHandler err, "CARGAR GRILLA"
End Sub

Sub Configurar_Grilla_Sede()
    With GridSede
        .Columns("Codigo").Visible = False
        .Columns("Descripcion").Width = 2850
    End With

    With GridSede.Columns("Sel")
        .TextAlignment = jgexAlignCenter
        .ColumnType = jgexCheckBox
        .EditType = jgexEditCheckBox
        .Width = 500
    End With
End Sub

Sub Seleccionados_Sede()
    Dim i As Integer, NroReg As Integer
    NroReg = GridSede.RowCount
    GridSede.MoveFirst
    
    sSedes = ""
    For i = 1 To NroReg
        If GridSede.Value(GridSede.Columns("SEL").Index) Then
            sSedes = Trim(sSedes) + "," + Trim(GridSede.Value(GridSede.Columns("Codigo").Index))
        End If
     
        GridSede.MoveNext
    Next i
    GridSede.MoveFirst
End Sub

Private Sub Imprimir()
    On Error GoTo hand
    Dim oo As Object
    Dim oRs As New ADODB.Recordset
    Dim RsTemp As ADODB.Recordset
    Dim Ruta As String
    Dim RutaFoto As String
    Dim x As Integer
    
    If GridEX1.RowCount = 0 Then Exit Sub
    stipo = "I"
    
    strSQL = "SELECT RutaFoto = ISNULL(Ruta_FotosTrab, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    RutaFoto = DevuelveCampo(strSQL, cCONNECT)
    
    Ruta = App.Path & "\Fotocheck" & vemp & ".xlt"
    
    GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    
    Set RsTemp = New ADODB.Recordset
    RsTemp.Fields.Append "Nombre", adChar, 150
    RsTemp.Fields.Append "Area", adChar, 100
    RsTemp.Fields.Append "Dni", adChar, 10
    RsTemp.Fields.Append "Codigo", adChar, 5
    RsTemp.Open
    
    oRs.MoveFirst
    Do While Not oRs.EOF
        If CBool(oRs.Fields("Sel").Value) = True Then
            RsTemp.AddNew
            RsTemp("Nombre") = Trim(oRs.Fields("Apellidos").Value) & vbCr & Trim(oRs.Fields("Nombres").Value)
            RsTemp("Area") = Trim(oRs.Fields("Area").Value)
            RsTemp("Dni") = Trim(oRs.Fields("Dni").Value)
            RsTemp("Codigo") = Trim(oRs.Fields("Codigo").Value)
            
            x = x + 1
            
            If x = 81 Then 'Se crea un nuevo libro(9 hojas por libro)
                Set oo = CreateObject("excel.application")
                oo.Workbooks.Open Ruta
                oo.Visible = True
                oo.DisplayAlerts = False
                oo.Run "reporte", RsTemp, RutaFoto
                
                Set oo = Nothing
                Set RsTemp = Nothing
                
                Set RsTemp = New ADODB.Recordset
                RsTemp.Fields.Append "Nombre", adChar, 150
                RsTemp.Fields.Append "Area", adChar, 100
                RsTemp.Fields.Append "Dni", adChar, 10
                RsTemp.Fields.Append "Codigo", adChar, 5
                RsTemp.Open
    
                x = 0
            End If
            
            'Insertamos
            strSQL = "RH_IMPRIMIR_FOTOCHECK_TRABAJADORES '" & stipo & "', '" & Trim(txtCod_Fabrica.Text) & "', '" & Trim(oRs.Fields("Tip_Trabajador").Value) & "','" & Trim(oRs.Fields("Cod_Trabajador").Value) & "','','','','','" & sAno & "','" & sMes & "','" & sSemana & "','" & sDuplicado & "'"
                
            Call ExecuteSQL(cCONNECT, strSQL)
        End If
   
        oRs.MoveNext
    Loop
    
    If x > 0 Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "reporte", RsTemp, RutaFoto
        Set oo = Nothing
    End If
    
    Set RsTemp = Nothing
    Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "Reporte"
    Set oo = Nothing
End Sub

Private Sub cmdCerrar_Click()
    FraDuplicado.Visible = False
    stipo = "V"
End Sub

