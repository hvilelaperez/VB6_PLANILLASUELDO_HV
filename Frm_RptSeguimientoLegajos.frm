VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_RptSeguimientoLegajos 
   Caption         =   "Reporte de Control de Legajos"
   ClientHeight    =   4665
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5610
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4665
   ScaleWidth      =   5610
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   3945
      Left            =   60
      TabIndex        =   7
      Top             =   30
      Width           =   5475
      Begin VB.CheckBox chkCesados 
         Caption         =   "Cesados"
         Height          =   285
         Left            =   4350
         TabIndex        =   19
         Top             =   600
         Width           =   975
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   1545
         Left            =   1590
         TabIndex        =   17
         Top             =   990
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   2725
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
         FormatStyle(1)  =   "Frm_RptSeguimientoLegajos.frx":0000
         FormatStyle(2)  =   "Frm_RptSeguimientoLegajos.frx":0138
         FormatStyle(3)  =   "Frm_RptSeguimientoLegajos.frx":01E8
         FormatStyle(4)  =   "Frm_RptSeguimientoLegajos.frx":029C
         FormatStyle(5)  =   "Frm_RptSeguimientoLegajos.frx":0374
         FormatStyle(6)  =   "Frm_RptSeguimientoLegajos.frx":042C
         FormatStyle(7)  =   "Frm_RptSeguimientoLegajos.frx":050C
         ImageCount      =   0
         PrinterProperties=   "Frm_RptSeguimientoLegajos.frx":052C
      End
      Begin VB.Frame Frame3 
         Caption         =   "Estado"
         Height          =   645
         Left            =   210
         TabIndex        =   16
         Top             =   2550
         Width           =   5055
         Begin VB.OptionButton optEntregado 
            Caption         =   "Entregado"
            Height          =   255
            Left            =   3270
            TabIndex        =   5
            Top             =   300
            Width           =   1185
         End
         Begin VB.OptionButton optPendiente 
            Caption         =   "Pendiente"
            Height          =   255
            Left            =   1830
            TabIndex        =   4
            Top             =   300
            Width           =   1185
         End
         Begin VB.OptionButton optTodos 
            Caption         =   "Todos"
            Height          =   255
            Left            =   600
            TabIndex        =   3
            Top             =   300
            Value           =   -1  'True
            Width           =   1005
         End
      End
      Begin VB.Frame FraFechas 
         Height          =   615
         Left            =   210
         TabIndex        =   11
         Top             =   3210
         Visible         =   0   'False
         Width           =   5055
         Begin MSComCtl2.DTPicker dtpFechaIni 
            Height          =   285
            Left            =   885
            TabIndex        =   12
            Top             =   210
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   503
            _Version        =   393216
            Format          =   103612419
            CurrentDate     =   37887
         End
         Begin MSComCtl2.DTPicker dtpFechaFin 
            Height          =   285
            Left            =   3435
            TabIndex        =   13
            Top             =   210
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   503
            _Version        =   393216
            Format          =   103612419
            CurrentDate     =   37887
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Hasta:"
            Height          =   195
            Left            =   2760
            TabIndex        =   15
            Top             =   255
            Width           =   465
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Desde:"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   255
            Width           =   510
         End
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1620
         MaxLength       =   3
         TabIndex        =   0
         Top             =   270
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2340
         TabIndex        =   8
         Top             =   270
         Width           =   2595
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2340
         TabIndex        =   2
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1620
         TabIndex        =   1
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Sede:"
         Height          =   195
         Left            =   300
         TabIndex        =   18
         Top             =   1020
         Width           =   420
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   300
         TabIndex        =   10
         Top             =   270
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador:"
         Height          =   195
         Left            =   300
         TabIndex        =   9
         Top             =   630
         Width           =   1170
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1650
      TabIndex        =   6
      Top             =   4080
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_RptSeguimientoLegajos.frx":0704
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RptSeguimientoLegajos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sEstado As String
Public TipoAdd As String
Public strSQL As String
Public Codigo As String
Public Descripcion As String
Dim sSedes As String

Private Sub Form_Load()
    dtpFechaIni.Value = "01/01/2021"
    dtpFechaFin.Value = Date
    sEstado = ""
    Sedes_Grilla
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Call Seleccionados
        Call Reporte
        
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If Txtcod_Fabrica.Text <> "" Then
            Txt_Tipo.SetFocus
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

Private Sub optEntregado_Click()
    If optEntregado.Value = True Then
        FraFechas.Visible = True
        dtpFechaIni.SetFocus
    End If
    sEstado = "E"
End Sub

Private Sub optPendiente_Click()
    FraFechas.Visible = False
    sEstado = "P"
End Sub

Private Sub optTodos_Click()
    FraFechas.Visible = False
    sEstado = ""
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
            'Me.Txt_Tipo.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    If Me.Txt_Planilla.Text <> "" Then Me.FunctButt1.SetFocus
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        Me.FunctButt1.SetFocus
                    Else
                        Me.Txt_Tipo = ""
                        Me.Txt_Planilla = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Sub Sedes_Grilla()
Dim SSQL As String
On Error GoTo hand
    SSQL = "EXEC RRHH_MUESTRA_SEDE"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(SSQL, cCONNECT)
    Configurar_Grilla_Sedes
Exit Sub
hand:
ErrorHandler err, "CARGAR GRILLA"
End Sub

Sub Configurar_Grilla_Sedes()
    With GridEX1
            .Columns("Codigo").Visible = False
            .Columns("Descripcion").Width = 2500
    End With
    With GridEX1.Columns("Sel")
      .TextAlignment = jgexAlignCenter
      .ColumnType = jgexCheckBox
      .EditType = jgexEditCheckBox
      .Width = 500
    End With
End Sub

Sub Seleccionados()
Dim i As Integer, NroReg As Integer
NroReg = GridEX1.RowCount
GridEX1.MoveFirst

sSedes = ""
For i = 1 To NroReg
    If GridEX1.Value(GridEX1.Columns("SEL").Index) Then
        sSedes = Trim(sSedes) + "," + Trim(GridEX1.Value(GridEX1.Columns("Codigo").Index))
    End If
    GridEX1.MoveNext
Next i
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim oRs As New Recordset
    Dim sCesados As String
    
    If sSedes = "" Then
        MsgBox "No seleccionó ninguna Sede..", vbCritical, "Mensaje al Usuario"
        Exit Sub
    End If
    
    If chkCesados.Value = 1 Then
        sCesados = "S"
    Else
        sCesados = "N"
    End If
    
    strSQL = "EXEC RH_LISTA_SEGUIMIENTO_DOCUMENTARIO '" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(Txt_Tipo.Text) & "','" & sEstado & "','" & dtpFechaIni.Value & "','" & dtpFechaFin.Value & "','" & sSedes & "','" & sCesados & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If oRs.RecordCount = 0 Then Exit Sub
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\Rpt_Listado_Control_Legajos.xlt"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", oRs, ""
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub
