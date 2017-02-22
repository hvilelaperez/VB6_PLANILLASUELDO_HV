VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRequerimientosPorCubrir 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Requerimientos por cubrir"
   ClientHeight    =   8790
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8865
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8790
   ScaleWidth      =   8865
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdVerOperarios 
      Caption         =   "&Ver Relación de Operarios"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   60
      TabIndex        =   10
      Top             =   8250
      Width           =   2760
   End
   Begin VB.TextBox Txtcod_Fabrica 
      Enabled         =   0   'False
      Height          =   285
      Left            =   990
      MaxLength       =   3
      TabIndex        =   8
      Top             =   150
      Width           =   465
   End
   Begin VB.TextBox TxtNom_Fabrica 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1470
      TabIndex        =   7
      Top             =   150
      Width           =   3615
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6390
      TabIndex        =   3
      Top             =   8250
      Width           =   1200
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7590
      TabIndex        =   2
      Top             =   8250
      Width           =   1200
   End
   Begin GridEX20.GridEX grxRequerimiento 
      Height          =   2925
      Left            =   60
      TabIndex        =   0
      Top             =   1050
      Width           =   8715
      _ExtentX        =   15372
      _ExtentY        =   5159
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      GridLines       =   2
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmRequerimientosPorCubrir.frx":0000
      Column(2)       =   "frmRequerimientosPorCubrir.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmRequerimientosPorCubrir.frx":016C
      FormatStyle(2)  =   "frmRequerimientosPorCubrir.frx":0298
      FormatStyle(3)  =   "frmRequerimientosPorCubrir.frx":0348
      FormatStyle(4)  =   "frmRequerimientosPorCubrir.frx":03FC
      FormatStyle(5)  =   "frmRequerimientosPorCubrir.frx":04D4
      FormatStyle(6)  =   "frmRequerimientosPorCubrir.frx":058C
      ImageCount      =   0
      PrinterProperties=   "frmRequerimientosPorCubrir.frx":066C
   End
   Begin GridEX20.GridEX grxRequerimiento_Detalle 
      Height          =   3765
      Left            =   60
      TabIndex        =   1
      Top             =   4410
      Width           =   8715
      _ExtentX        =   15372
      _ExtentY        =   6641
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmRequerimientosPorCubrir.frx":083C
      Column(2)       =   "frmRequerimientosPorCubrir.frx":0904
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmRequerimientosPorCubrir.frx":09A8
      FormatStyle(2)  =   "frmRequerimientosPorCubrir.frx":0AD4
      FormatStyle(3)  =   "frmRequerimientosPorCubrir.frx":0B84
      FormatStyle(4)  =   "frmRequerimientosPorCubrir.frx":0C38
      FormatStyle(5)  =   "frmRequerimientosPorCubrir.frx":0D10
      FormatStyle(6)  =   "frmRequerimientosPorCubrir.frx":0DC8
      ImageCount      =   0
      PrinterProperties=   "frmRequerimientosPorCubrir.frx":0EA8
   End
   Begin VB.Label Label54 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "Fabrica"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   9
      Top             =   195
      Width           =   735
   End
   Begin VB.Label lblRequerimiento 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   330
      Left            =   3360
      TabIndex        =   6
      Top             =   4050
      Width           =   1200
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "DETALLE DEL REQUERIMIENTO Nª:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   5
      Top             =   4170
      Width           =   3270
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "RELACION DE REQUERIMIENTOS POR CUBRIR"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   4
      Top             =   810
      Width           =   4245
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      BorderWidth     =   2
      Height          =   555
      Left            =   15
      Top             =   15
      Width           =   8865
   End
End
Attribute VB_Name = "frmRequerimientosPorCubrir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public oPARENT As Object
Public REQUERIMIENTO As Integer
Public SECUENCIA As Integer
Public COD_FABRICA As String
Public CODIGO As String, DESCRIPCION As String

Private strSQL As String

Private Sub cmdVerOperarios_Click()
    With frmOperariosDeRequerimiento
        .COD_FABRICA = COD_FABRICA
        .REQUERIMIENTO = grxRequerimiento.Value(grxRequerimiento.Columns("NUM_REQUERIMIENTO").Index)
        .SECUENCIA = grxRequerimiento_Detalle.Value(grxRequerimiento_Detalle.Columns("SECUENCIA").Index)
        
        .Txtcod_Fabrica = COD_FABRICA
        .TxtNom_Fabrica = TxtNom_Fabrica
        .txtNumRequerimiento = grxRequerimiento.Value(grxRequerimiento.Columns("NUM_REQUERIMIENTO").Index)
        .txtSecuencia = grxRequerimiento_Detalle.Value(grxRequerimiento_Detalle.Columns("SECUENCIA").Index)
        .Show 1
    End With
End Sub

Private Sub Form_Load()
    strSQL = "RH_muestra_requerimientos_cabecera_autorizados '" & COD_FABRICA & "'"
    With grxRequerimiento
        Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
        With .Columns("NUM_REQUERIMIENTO")
            .Width = 800
            .Caption = "Nª REQ."
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
        With .Columns("DESCRIPCION")
            .Width = 5000
            .Caption = "Descripción"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("FEC_AUTORIZACION")
            .Width = 2000
            .Caption = "Descripción"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
    End With
End Sub

Private Sub grxRequerimiento_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Dim iNumRequrimiento As Integer
    
    iNumRequrimiento = grxRequerimiento.Value(grxRequerimiento.Columns("NUM_REQUERIMIENTO").Index)
    lblRequerimiento.Caption = iNumRequrimiento
    strSQL = "RH_muestra_requerimientos_detalle_por_cubrir '" & COD_FABRICA & "', " & CStr(iNumRequrimiento)
    With grxRequerimiento_Detalle
        Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
        With .Columns("SECUENCIA")
            .Width = 500
            .Caption = "SEC"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
        With .Columns("COD_OCUPACION")
            .Width = 1200
            .Caption = "Cod. Ocupa."
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
        With .Columns("DES_OCUPACION")
            .Width = 1800
            .Caption = "Ocupación"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignLeft
        End With
        With .Columns("SALDO")
            .Width = 1000
            .Caption = "Saldo"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignRight
        End With
        With .Columns("NUM_TRABAJADORES_REQUERIDOS")
            .Width = 1000
            .Caption = "Trab. Req"
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignRight
        End With
        With .Columns("NUM_TRABAJADORES_ATENDIDOS")
            .Width = 1100
            .Caption = "Trab. Aten."
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignRight
        End With
    End With
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
    End If
End Sub

Private Sub cmdAceptar_Click()
    REQUERIMIENTO = lblRequerimiento.Caption
    SECUENCIA = grxRequerimiento_Detalle.Value(grxRequerimiento_Detalle.Columns("SECUENCIA").Index)
    With oPARENT
        .REQUERIMIENTO = REQUERIMIENTO
        .SECUENCIA = SECUENCIA
    End With
    Unload Me
End Sub

Private Sub cmdSalir_Click()
    REQUERIMIENTO = 0
    Unload Me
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        CODIGO = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If CODIGO <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
