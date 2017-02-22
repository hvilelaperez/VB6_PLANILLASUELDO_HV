VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Reporte_Marcaciones 
   Caption         =   "Form1"
   ClientHeight    =   6705
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6705
   ScaleWidth      =   14520
   StartUpPosition =   3  'Windows Default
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
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   14295
      Begin VB.CommandButton CmdImprimir 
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
         Height          =   975
         Left            =   11520
         Picture         =   "Frm_Reporte_Marcaciones.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   360
         Width           =   975
      End
      Begin VB.Frame Frame2 
         Height          =   1080
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   9615
         Begin VB.TextBox TxtNom_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1830
            TabIndex        =   6
            Top             =   240
            Width           =   2295
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Alignment       =   2  'Center
            Enabled         =   0   'False
            Height          =   285
            Left            =   1080
            MaxLength       =   3
            TabIndex        =   5
            Text            =   "001"
            Top             =   240
            Width           =   735
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   1080
            ScrollBars      =   1  'Horizontal
            TabIndex        =   4
            Top             =   600
            Width           =   735
         End
         Begin VB.TextBox Txt_Planilla 
            Height          =   285
            Left            =   1830
            TabIndex        =   3
            Top             =   600
            Width           =   2295
         End
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   330
            Left            =   5520
            TabIndex        =   11
            Top             =   480
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   582
            _Version        =   393216
            CustomFormat    =   "MMMMMMMM yyyy"
            Format          =   118358019
            CurrentDate     =   44097
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes:"
            Height          =   195
            Left            =   4680
            TabIndex        =   10
            Top             =   600
            Width           =   675
         End
         Begin VB.Line Line1 
            BorderWidth     =   2
            X1              =   4320
            X2              =   4320
            Y1              =   240
            Y2              =   840
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   120
            TabIndex        =   8
            Top             =   285
            Width           =   570
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla"
            Height          =   195
            Left            =   120
            TabIndex        =   7
            Top             =   645
            Width           =   855
         End
      End
      Begin VB.CommandButton CmdBuscar 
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
         Height          =   975
         Left            =   10440
         Picture         =   "Frm_Reporte_Marcaciones.frx":1AB2
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   360
         Width           =   975
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4935
      Left            =   120
      TabIndex        =   12
      Top             =   1680
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   8705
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
      Column(1)       =   "Frm_Reporte_Marcaciones.frx":2A90
      Column(2)       =   "Frm_Reporte_Marcaciones.frx":2B58
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Reporte_Marcaciones.frx":2BFC
      FormatStyle(2)  =   "Frm_Reporte_Marcaciones.frx":2D34
      FormatStyle(3)  =   "Frm_Reporte_Marcaciones.frx":2DE4
      FormatStyle(4)  =   "Frm_Reporte_Marcaciones.frx":2E98
      FormatStyle(5)  =   "Frm_Reporte_Marcaciones.frx":2F70
      FormatStyle(6)  =   "Frm_Reporte_Marcaciones.frx":3028
      ImageCount      =   0
      PrinterProperties=   "Frm_Reporte_Marcaciones.frx":3108
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Reporte_Marcaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, Descripcion As String
Dim strSQL As String, sAno As String, sMes As String

Sub mostrar()
On Error GoTo Fin

    sAno = Format(dtpAnoMes, "yyyy")
    sMes = Format(dtpAnoMes, "mm")
    
    strSQL = " EXEC RRHH_MARCACIONES_RELOJ  '" & Trim(Txt_Tipo.Text) & "','" & Trim(sAno) & "','" & Trim(sMes) & "'"
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Formato_Grilla
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub CmdBuscar_Click()
mostrar
End Sub

Private Sub CmdImprimir_Click()

If GridEX1.RowCount = 0 Then Exit Sub
Call ReporteLista

End Sub

Sub ReporteLista()

Dim oo As Object
Dim men As String

On Error GoTo ErrorImpresion
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptListaMarcaciones.xlt"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub Form_Load()
    Dtp_Fecha = Now
    BuscaFabrica 1
    dtpAnoMes = Now
End Sub


Public Sub BUSCA_TIPTRABAJADORING(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='" & TxtCod_Fabrica.Text & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% And cod_Fabrica ='" & TxtCod_Fabrica & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & TxtCod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo.Text = Trim(Codigo)
                        Me.Txt_Planilla.Text = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
                    
                    
'                    If Txtcod_Fabrica = "001" Then
''                        txtAnhioSem.SetFocus
'
'                    Else
'                        dtpAnoMes.SetFocus
'                    End If

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADORING(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADORING(1)

            
        End If

        cmdBuscar.SetFocus

    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADORING(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADORING(1)

            
        End If
        cmdBuscar.SetFocus
'        Txt_tipo_ingreso.SetFocus
'        Limpiar_Reingresos

    End If
    
End Sub

Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    TxtCod_Fabrica = Trim(TxtCod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = TxtCod_Fabrica
    Select Case opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & TxtCod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    TxtCod_Fabrica = ""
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
            TxtCod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                TxtCod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    
'    Txt_Tipo.SetFocus
    
    Unload frmBusqGeneral
   
    
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Sub Formato_Grilla()

    GridEX1.Columns("Codigo Trabajador").Width = 700
    GridEX1.Columns("Datos Trabajador").Width = 3700
    GridEX1.Columns("FechaHoraMarcacion").Width = 2700


    
End Sub
