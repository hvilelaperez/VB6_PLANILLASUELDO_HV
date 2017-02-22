VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmConsultaTrabajador 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de trabajador"
   ClientHeight    =   9615
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   10185
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9615
   ScaleWidth      =   10185
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame famDatos 
      Appearance      =   0  'Flat
      Caption         =   "DATOS"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   4455
      Left            =   30
      TabIndex        =   10
      Top             =   5040
      Width           =   10155
      Begin VB.TextBox txtFinContrato 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   2070
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   2550
         Width           =   1965
      End
      Begin VB.TextBox txtDesTipDoc 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   3060
         Locked          =   -1  'True
         TabIndex        =   25
         Top             =   870
         Width           =   3135
      End
      Begin VB.TextBox txtCodTipDoc 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   2070
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   870
         Width           =   945
      End
      Begin VB.TextBox txtCodTrabajador 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   2070
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   300
         Width           =   945
      End
      Begin VB.PictureBox pctFoto 
         BackColor       =   &H00808080&
         Height          =   3240
         Left            =   6450
         MouseIcon       =   "frmConsultaTrabajador.frx":0000
         MousePointer    =   99  'Custom
         ScaleHeight     =   3180
         ScaleWidth      =   3330
         TabIndex        =   22
         ToolTipText     =   "Cargar Imagen"
         Top             =   930
         Width           =   3390
      End
      Begin VB.TextBox txtIngreso 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   2070
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   2010
         Width           =   1965
      End
      Begin VB.TextBox txtDni 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   2070
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   1440
         Width           =   1965
      End
      Begin VB.TextBox txtDesTrabajador 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   3060
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   300
         Width           =   6915
      End
      Begin VB.TextBox txtDesCenCos 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   3060
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   3090
         Width           =   3135
      End
      Begin VB.TextBox txtCodCenCos 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   2070
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   3090
         Width           =   945
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "FIN CONTRA."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   150
         TabIndex        =   27
         Top             =   2595
         Width           =   1770
      End
      Begin VB.Shape Shape1 
         BackStyle       =   1  'Opaque
         BorderWidth     =   2
         FillStyle       =   7  'Diagonal Cross
         Height          =   3450
         Left            =   6360
         Top             =   840
         Width           =   3585
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "INGRESO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   150
         TabIndex        =   21
         Top             =   2055
         Width           =   1245
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "N° DOC."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   150
         TabIndex        =   19
         Top             =   1485
         Width           =   1080
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "TIPO DOC."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   150
         TabIndex        =   17
         Top             =   915
         Width           =   1440
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "TRABAJADOR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   270
         Left            =   150
         TabIndex        =   15
         Top             =   345
         Width           =   1830
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "CENT.COST."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   150
         TabIndex        =   14
         Top             =   3135
         Width           =   1635
      End
   End
   Begin VB.Frame famCabecera 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   1455
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   10185
      Begin VB.TextBox txtCodTrabajadorFND 
         BackColor       =   &H80000018&
         Enabled         =   0   'False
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
         Left            =   3120
         TabIndex        =   9
         Top             =   930
         Width           =   555
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8850
         TabIndex        =   8
         Top             =   210
         Width           =   1185
      End
      Begin VB.OptionButton OptTrabajador 
         BackColor       =   &H00C0C0C0&
         Caption         =   "X TRABAJADOR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   180
         TabIndex        =   7
         Top             =   960
         Width           =   2655
      End
      Begin VB.OptionButton OptCencos 
         BackColor       =   &H00C0C0C0&
         Caption         =   "X CENTRO DE COSTO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   180
         TabIndex        =   6
         Top             =   600
         Width           =   2895
      End
      Begin VB.TextBox txtCodCenCosFND 
         BackColor       =   &H80000018&
         Enabled         =   0   'False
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
         Left            =   3120
         TabIndex        =   5
         Top             =   570
         Width           =   555
      End
      Begin VB.TextBox txtDesCenCosFND 
         BackColor       =   &H80000018&
         Enabled         =   0   'False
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
         Left            =   3720
         TabIndex        =   4
         Top             =   570
         Width           =   4545
      End
      Begin VB.TextBox txtCodDniFND 
         BackColor       =   &H80000018&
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
         Left            =   3120
         TabIndex        =   0
         Top             =   210
         Width           =   1695
      End
      Begin VB.OptionButton OptDni 
         BackColor       =   &H00C0C0C0&
         Caption         =   "X DNI"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   180
         TabIndex        =   3
         Top             =   240
         Value           =   -1  'True
         Width           =   2895
      End
      Begin VB.TextBox txtDesTrabajadorFND 
         BackColor       =   &H80000018&
         Enabled         =   0   'False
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
         Left            =   3720
         TabIndex        =   2
         Top             =   930
         Width           =   4545
      End
   End
   Begin GridEX20.GridEX grxDatos 
      Height          =   3585
      Left            =   0
      TabIndex        =   16
      Top             =   1440
      Width           =   10200
      _ExtentX        =   17992
      _ExtentY        =   6324
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      RowHeight       =   21
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorHeader =   14737632
      HeaderFontName  =   "Verdana"
      HeaderFontBold  =   -1  'True
      HeaderFontSize  =   6.75
      HeaderFontWeight=   700
      FontName        =   "Arial"
      GridLinesColor  =   12632256
      ColumnHeaderHeight=   270
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmConsultaTrabajador.frx":030A
      Column(2)       =   "frmConsultaTrabajador.frx":03D2
      FmtConditionsCount=   1
      FmtCondition(1) =   "frmConsultaTrabajador.frx":0476
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmConsultaTrabajador.frx":053A
      FormatStyle(2)  =   "frmConsultaTrabajador.frx":0662
      FormatStyle(3)  =   "frmConsultaTrabajador.frx":0712
      FormatStyle(4)  =   "frmConsultaTrabajador.frx":07C6
      FormatStyle(5)  =   "frmConsultaTrabajador.frx":089E
      FormatStyle(6)  =   "frmConsultaTrabajador.frx":0956
      ImageCount      =   0
      PrinterProperties=   "frmConsultaTrabajador.frx":0A36
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   11760
      Top             =   4050
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmConsultaTrabajador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Public CODIGO_AUXILIAR As String
Public Paso As Boolean


Private sOpcion As String
Private strSQL As String
Dim sRuta As String

Private Sub cmdBuscar_Click()
    
    
    On Error GoTo SALTO_ERROR

    strSQL = "EXEC RH_LISTA_TG_OPERARIO '" & sOpcion & "','" & Trim(txtCodDniFND) & "','" & Trim(txtCodTrabajadorFND) & "','" & Trim(txtCodCenCosFND) & "'"
    Set grxDatos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Call CONFIGURA_GRILLA
'    grxDatos.SetFocus
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption


End Sub


Private Sub CONFIGURA_GRILLA()
    On Error GoTo SALTO_ERROR
    Dim C As Integer
    With grxDatos
        For C = 1 To .Columns.Count
            .Columns(C).Visible = False
            .Columns(C).HeaderAlignment = jgexAlignCenter
            .Columns(C).TextAlignment = jgexAlignCenter
        Next C
        With .Columns("COD.TRAB.")
            .HeaderAlignment = jgexAlignCenter
            .Visible = True
            .Width = 1000
        End With
        With .Columns("TRABAJADOR")
            .Visible = True
            .Width = 3200
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("FEC.INI.")
            .Visible = True
            .Width = 1000
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("TIP.DOC")
            .Visible = True
            .Width = 1200
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("NUM.DOC")
            .Visible = True
            .Width = 1200
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("CENTRO DE COSTOS")
            .Visible = True
            .Width = 2000
            .TextAlignment = jgexAlignLeft
        End With
        
        
    End With
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Private Sub PASAR_DATOS()
    On Error GoTo SALTO_ERROR
    
    If grxDatos.RowCount = 0 Then Exit Sub

    
    With grxDatos
        txtCodTrabajador.Text = UCase(grxDatos.Value(grxDatos.Columns("COD.TRAB.").Index))
        txtDesTrabajador.Text = UCase(grxDatos.Value(grxDatos.Columns("TRABAJADOR").Index))
        txtCodTipDoc.Text = UCase(grxDatos.Value(grxDatos.Columns("COD.TIP.DOC.").Index))
        txtDesTipDoc.Text = UCase(grxDatos.Value(grxDatos.Columns("TIP.DOC").Index))
        txtDni.Text = grxDatos.Value(grxDatos.Columns("NUM.DOC").Index)
        txtIngreso.Text = grxDatos.Value(grxDatos.Columns("FEC.INI.").Index)
        txtCodCenCos.Text = UCase(grxDatos.Value(grxDatos.Columns("COD.CEN.COS.").Index))
        txtDesCenCos.Text = UCase(grxDatos.Value(grxDatos.Columns("CENTRO DE COSTOS").Index))
        txtFinContrato.Text = IIf(IsNull(grxDatos.Value(grxDatos.Columns("FEC.FIN").Index)), "", grxDatos.Value(grxDatos.Columns("FEC.FIN").Index))
        
        strSQL = "SELECT  RutaFotoTrabajadores From RH_Control"
        sRuta = DevuelveCampo(strSQL, cCONNECT)
              
        CargaPictureBox pctFoto, sRuta & IIf(Trim(grxDatos.Value(grxDatos.Columns("NUM.DOC").Index)) = "", "NoImagen", Trim(grxDatos.Value(grxDatos.Columns("NUM.DOC").Index))) & ".jpg", sRuta & "NoImagen.jpg"
    End With
    If OptDni.Value = True Then
        SombreaTexto txtCodDniFND
    End If
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub


Private Sub Form_Load()
    sOpcion = "1"
End Sub

Private Sub grxDatos_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    If IsNull(grxDatos.Value(grxDatos.Columns("COD.TRAB.").Index)) = False Then
        If Trim(grxDatos.Value(grxDatos.Columns("COD.TRAB.").Index)) <> "" Then
            PASAR_DATOS
        End If
    End If
End Sub

Private Sub OptCencos_Click()
    sOpcion = "2"
    LIMPIA_BUSQUEDA
    txtCodDniFND.Enabled = False
    txtCodCenCosFND.Enabled = True
    txtDesCenCosFND.Enabled = True
    txtCodTrabajadorFND.Enabled = False
    txtDesTrabajadorFND.Enabled = False

End Sub

Private Sub OptDni_Click()
    sOpcion = "1"
    LIMPIA_BUSQUEDA
    txtCodDniFND.Enabled = True
    txtCodCenCosFND.Enabled = False
    txtDesCenCosFND.Enabled = False
    txtCodTrabajadorFND.Enabled = False
    txtDesTrabajadorFND.Enabled = False
End Sub
Sub LIMPIA_BUSQUEDA()

    txtCodDniFND.Text = ""
    txtCodCenCosFND.Text = ""
    txtDesCenCosFND.Text = ""
    txtCodTrabajadorFND.Text = ""
    txtDesTrabajadorFND.Text = ""
    
End Sub

Private Sub OptTrabajador_Click()
    sOpcion = "3"
    LIMPIA_BUSQUEDA
    txtCodDniFND.Enabled = False
    txtCodCenCosFND.Enabled = False
    txtDesCenCosFND.Enabled = False
    txtCodTrabajadorFND.Enabled = True
    txtDesTrabajadorFND.Enabled = True

End Sub

Private Sub txtCodCenCosFND_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BUSCA_CENCOS (1)
End Sub

Private Sub txtCodDniFND_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdBuscar_Click
End Sub

Private Sub BUSCA_CENCOS(opcion As Integer)
    On Error GoTo SALTO_ERROR
    
    Dim oRs As Recordset
    Dim sTitulo As String
    Dim iRegistros As Long
        
    sTitulo = "BUSQUEDA DE CENTRO DE COSTOS "
    
    
    txtCodCenCosFND = UCase(Trim(txtCodCenCosFND.Text))
    txtDesCenCosFND = UCase(Trim(txtDesCenCosFND.Text))

    
    strSQL = "SELECT Cod_CenCost AS [COD.CEN.COS],Descripcion AS [CENTRO DE COSTO] FROM Rh_Centros_Costos "
    
    Select Case opcion
        'BUSCA POR CODIGO
        Case 1: strSQL = strSQL & "WHERE Cod_CenCost LIKE '%" & txtCodCenCosFND.Text & "%' ORDER BY Cod_CenCost"
        'BUSCA POR DESCRIPCION
        Case 2: strSQL = strSQL & "WHERE Descripcion LIKE '%" & txtDesCenCosFND.Text & "%' ORDER BY Descripcion"
        
    End Select
    
    
    
    With frmBusqGeneral
        .Caption = sTitulo
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        With .DGridLista
            .Columns(1).Width = 800
            .Columns(1).TextAlignment = jgexAlignCenter
            .Columns(2).Width = 4000
        End With
        
        Set oRs = .DGridLista.ADORecordset
        iRegistros = oRs.RecordCount
        If iRegistros > 1 Then .Show vbModal
        If iRegistros = 1 Then .cmdAceptar_Click
        
        If Codigo <> "" Then
            
            txtCodCenCosFND = Codigo
            txtDesCenCosFND = Descripcion
            cmdBuscar.SetFocus
            
        Else
            
            txtCodCenCosFND = Empty
            txtDesCenCosFND = Empty
            
        End If
    End With
    Unload frmBusqGeneral
    Codigo = Empty
    Descripcion = Empty
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTitulo
End Sub

Private Sub txtCodTrabajadorFND_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BUSCA_TRABAJADOR (1)
    End If
End Sub
Private Sub BUSCA_TRABAJADOR(opcion As Integer)
    On Error GoTo SALTO_ERROR
    
    Dim oRs As Recordset
    Dim sTitulo As String, sCod_Usuario As String
    Dim iRegistros As Long
        
    sTitulo = "BUSQUEDA DE TRABAJADOR"
    
    txtCodTrabajadorFND = UCase(Trim(txtCodTrabajadorFND.Text))
    txtDesTrabajadorFND = UCase(Trim(txtDesTrabajadorFND.Text))
    
    strSQL = "SELECT T.Tip_Trabajador + T.Cod_Trabajador AS [COD.TRA.], T.Apellido_Paterno + ' ' + T.Apellido_Materno + ' ' + T.Nombre_Trabajador AS TRABAJADOR FROM dbo.TG_Operario AS T WHERE T.COD_FABRICA='001' AND FEC_CESE IS NULL AND T.TIP_TRABAJADOR + T.COD_TRABAJADOR <> 'O9999' "
 
    
    
    Select Case opcion
        'BUSCA POR CODIGO
        Case 1: strSQL = strSQL & "AND T.Tip_Trabajador + T.Cod_Trabajador LIKE '%" & Trim(txtCodTrabajadorFND) & "%' ORDER BY T.Tip_Trabajador + T.Cod_Trabajador "
        'BUSCA POR DESCRIPCION
        Case 2: strSQL = strSQL & "AND T.Apellido_Paterno + ' ' + T.Apellido_Materno + ' ' + T.Nombre_Trabajador  LIKE '%" & txtDesTrabajadorFND.Text & "%' ORDER BY Apellido_Paterno,Apellido_Materno,Nombre_Trabajador "
    End Select
    
    

    
    
    With frmBusqGeneral
        .Caption = sTitulo
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        With .DGridLista
            .Columns(1).Width = 800
            .Columns(1).TextAlignment = jgexAlignLeft
            .Columns(2).Width = 4000
        End With
        
        Set oRs = .DGridLista.ADORecordset
        iRegistros = oRs.RecordCount
        If iRegistros > 1 Then .Show vbModal
        If iRegistros = 1 Then .cmdAceptar_Click
        
        If Codigo <> "" Then
            txtCodTrabajadorFND = Codigo
            txtDesTrabajadorFND = UCase(Descripcion)
            
            cmdBuscar.SetFocus
            
        Else
            txtCodTrabajadorFND = Empty
            txtDesTrabajadorFND = Empty

        End If
    End With
    Unload frmBusqGeneral
    Codigo = Empty
    Descripcion = Empty
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTitulo
End Sub
Private Sub txtDesCenCosFND_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BUSCA_CENCOS (2)
End Sub

Private Sub txtDesTrabajadorFND_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BUSCA_TRABAJADOR (2)
    End If
End Sub
