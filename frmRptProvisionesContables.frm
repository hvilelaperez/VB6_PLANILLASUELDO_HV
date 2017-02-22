VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmRptProvisionesContables 
   Caption         =   "Provisiones Contables"
   ClientHeight    =   2820
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8895
   LinkTopic       =   "Form1"
   ScaleHeight     =   2820
   ScaleWidth      =   8895
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCTS 
      Height          =   675
      Left            =   2700
      TabIndex        =   22
      Top             =   960
      Visible         =   0   'False
      Width           =   6135
      Begin VB.TextBox txtImp_Gratificacion 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   23
         Top             =   180
         Width           =   1395
      End
      Begin VB.Label Label5 
         Caption         =   "Imp.Gratificacion"
         Height          =   375
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   1245
      End
   End
   Begin VB.Frame famGenerarInfContable 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1245
      Left            =   1860
      TabIndex        =   15
      Top             =   1560
      Visible         =   0   'False
      Width           =   5715
      Begin VB.TextBox txtAñoGenerar 
         Alignment       =   2  'Center
         BackColor       =   &H00F3F3F3&
         Enabled         =   0   'False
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
         Left            =   240
         TabIndex        =   20
         Top             =   600
         Width           =   855
      End
      Begin VB.CommandButton cmdGenerar 
         Caption         =   "&Generar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3240
         TabIndex        =   19
         Top             =   540
         Width           =   975
      End
      Begin VB.CommandButton CmdCancelarGenerar 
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
         Height          =   405
         Left            =   4230
         TabIndex        =   18
         Top             =   540
         Width           =   1095
      End
      Begin VB.ComboBox cbMes 
         Height          =   315
         ItemData        =   "frmRptProvisionesContables.frx":0000
         Left            =   1110
         List            =   "frmRptProvisionesContables.frx":0028
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   600
         Width           =   1845
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "AÑO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   240
         TabIndex        =   21
         Top             =   390
         Width           =   345
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "MES"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1110
         TabIndex        =   16
         Top             =   390
         Width           =   345
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   1035
         Left            =   60
         Top             =   180
         Width           =   5595
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Salir"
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
      Left            =   7530
      TabIndex        =   13
      Top             =   1800
      Width           =   1335
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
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
      Left            =   6300
      TabIndex        =   5
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   2700
      TabIndex        =   9
      Top             =   -60
      Width           =   6135
      Begin VB.TextBox txtAño 
         Height          =   285
         Left            =   5160
         TabIndex        =   4
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox Txt_Tipoplanilla 
         Height          =   285
         Left            =   1200
         TabIndex        =   2
         Top             =   585
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1930
         TabIndex        =   3
         Top             =   585
         Width           =   2600
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1930
         TabIndex        =   1
         Top             =   240
         Width           =   2600
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1200
         MaxLength       =   3
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Año"
         Height          =   195
         Left            =   4710
         TabIndex        =   12
         Top             =   300
         Width           =   285
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   150
         TabIndex        =   11
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label10 
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   150
         TabIndex        =   10
         Top             =   300
         Width           =   570
      End
   End
   Begin VB.OptionButton optTipo 
      Caption         =   "  Provision de Gratificaciones"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   1
      Left            =   60
      TabIndex        =   8
      Top             =   360
      Width           =   2775
   End
   Begin VB.OptionButton optTipo 
      Caption         =   "  Provision de CTS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   2
      Left            =   60
      TabIndex        =   7
      Top             =   660
      Width           =   2415
   End
   Begin VB.OptionButton optTipo 
      Caption         =   "  Provisiones Vacaciones"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   0
      Left            =   60
      TabIndex        =   6
      Top             =   60
      Value           =   -1  'True
      Width           =   2415
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   60
      TabIndex        =   14
      Top             =   1800
      Width           =   3045
      _ExtentX        =   5371
      _ExtentY        =   900
      Custom          =   "0~0~GENERAR~Verdadero~Verdadero~&Generar Información Contable~0~0~1~~0~Falso~Falso~&Generar Información Contable~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   3000
      ControlHeigth   =   490
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3150
      Top             =   1830
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   60
      X2              =   8820
      Y1              =   1740
      Y2              =   1740
   End
End
Attribute VB_Name = "frmRptProvisionesContables"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private bOpcion As Byte
Private strSQL As String
Public CODIGO As String, DESCRIPCION As String


Private Sub cmdGenerar_Click()
    If Len(Trim(txtAño)) = 0 Then
        MsgBox "No ha ingresado el año.....", vbExclamation
        famGenerarInfContable.Visible = False
        txtAño.SetFocus
        Exit Sub
    End If
    If Len(Trim(Txtcod_Fabrica)) = 0 Then
        MsgBox "No ha ingresado la fábrica.....", vbExclamation
        famGenerarInfContable.Visible = False
        Txtcod_Fabrica.SetFocus
        Exit Sub
    End If
    If Len(Trim(Txt_Tipoplanilla)) = 0 Then
        MsgBox "No ha ingresado  la planilla.....", vbExclamation
        famGenerarInfContable.Visible = False
        Txt_Tipoplanilla.SetFocus
        Exit Sub
    End If
    

    On Error GoTo SALTO_ERROR
    Dim oRs As Recordset
    Dim sMes As String
    
    sMes = Right("00" & Trim(CStr(cbMes.ListIndex + 1)), 2)
    strSQL = "CN_MUESTRA_DATA_PROVISION_VACACIONES '" & Txtcod_Fabrica & "','" & Txt_Tipoplanilla & "','" & CStr(Val(txtAñoGenerar.Text)) & "','" & CStr(bOpcion) & "', 'S', '" & sMes & "', '" & vusu & "', '" & ComputerName & "'," & CStr(Val(txtImp_Gratificacion.Text))
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos con los" & vbNewLine & "parámetros ingresados...", vbExclamation, "Dpartamento de Sistemas"
        Exit Sub
    End If
    MsgBox "El proceso se ha realizado satisfactoriamente.....", vbInformation
    
'    Dim C As Integer'
'
'    For C = 0 To oRs.Fields.Count - 1
'        '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'        '==> BUSCO EL MES
'        '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'        If UCase(cbMes.Text) = UCase(Trim(oRs.Fields(C).Name)) Then
'            '++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'            '==> LLENO LA CABECERA
'            '++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'            Dim dblTC As Double
'            Dim sFechaComprobante As String
'
'            sMes = Right("00" & CStr(cbMes.ListIndex + 1), 2)
'            sFechaComprobante = "01/" & sMes & "/" & txtAñoGenerar
'            sFechaComprobante = FinDelMes(sFechaComprobante)
'
'            strSQL = "SELECT ISNULL(TIPO_VENTA,0) FROM CN_TIPOCAMBIO WHERE FECHA = '" & Date & "'"
'            dblTC = DevuelveCampo(strSQL, cCONNECT)
'            strSQL = "EXEC CN_MOVIMIENTO_MAN_OUTPUT 'I' , 0, '53', '" & txtAñoGenerar & "', '" & sMes & "', 0, '', '" & sFechaComprobante & "', '' , '" & vusu & "', '" & ComputerName & "'," & CStr(dblTC) & ", 0, 'SOL' ,'N' ,  '', 'C' , 0"
'
'            Dim oRsT As New Recordset
'            Set oRsT = CargarRecordSetDesconectado(strSQL, cCONNECT)
'            If oRsT.RecordCount > 0 Then
'                Dim iNumRegistro As Integer
'                Dim iNumTransaccion As Integer
'
'                iNumRegistro = oRs.Fields("Num_Registro").Value
'                iNumTransaccion = oRs.Fields("Num_Transaccion").Value
'                oRsT.MoveFirst
'                '++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'                '==> LLENO EL DETALLE
'                '++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'                oRs.MoveFirst
'                Do While Not oRs.EOF
'                   'EXEC CN_MOVIMIENTO_Detalle_MAN  'I', iNumTransaccion ,  "53" ,
'                   '                                val(txtAñoGenerar) , sMes , iNumRegistro , 0, @Cod_CtaConCIF ,
'                   '                                @Cod_TipDoc , @Ser_Docum , @Num_Docum , @NUM_RUC,
'                   '                                @Cod_TipAnex , @Cod_Anxo , 'D' , @DET_SOL_IMPORTE_CIF , @DET_DOL_IMPORTE_CIF,
'                   '                                0 ,  'SOL', dblTC,
'                   '                                'CO' , @Num_Corre , '' , @Cod_Usuario ,
'                   '                                ComputerName,  '' , @Cod_CenCosto , NULL ,
'                   '                                '' , @Tipo_Cambio_Otros , @Cod_Moneda ,
'                   '                                'C' , 'N', 'N', @ERROUTPUT  OUTPUT
'                   oRs.MoveNext
'                Loop
'
'            End If
'
'
'
'            Exit For
'        End If
'    Next C
    Exit Sub
    
SALTO_ERROR:
    ErrorHandler Err, "Reporte"
End Sub

Private Sub Form_Load()
    bOpcion = 1: txtAño.Text = CStr(Year(Date))
    
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

    FunctButt1.FunctionsUser = sSeguridad
End Sub



Private Sub Frame2_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub optTipo_Click(Index As Integer)
    bOpcion = CByte(Index + 1)
    If Index = 2 Then
        fraCTS.Visible = True
    Else
        fraCTS.Visible = False
        txtImp_Gratificacion.Text = "0"
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaFabrica 1
    End If
End Sub

Private Sub txtImp_Gratificacion_GotFocus()
    SelectionText txtImp_Gratificacion
End Sub

Private Sub txtImp_Gratificacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdImprimir.SetFocus
    End If

End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaFabrica 2
    End If
End Sub

Private Sub Txt_Tipoplanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(Me.Txt_Tipoplanilla.Text) = "" Then Call Me.BUSCA_TIPTRABAJADOR(3) _
      Else Call Me.BUSCA_TIPTRABAJADOR(1)
    End If
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If fraCTS.Visible Then
            txtImp_Gratificacion.SetFocus
        Else
            cmdImprimir.SetFocus
        End If
    End If
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(ActionName)
        Case "GENERAR":
            cbMes.ListIndex = 0
            txtAñoGenerar = txtAño
            famGenerarInfContable.Visible = True
    End Select
End Sub

Private Sub CmdCancelarGenerar_Click()
    famGenerarInfContable.Visible = False
End Sub


Private Sub cmdImprimir_Click()
    Call Reporte
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub



'************************************************************************************************************************************************************************************
'==> PROCEDIMIENTOS DE USUARIO
'************************************************************************************************************************************************************************************
Private Sub BuscaFabrica(Opcion As Integer)
    Dim iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    Select Case Opcion
        Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
        Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = Empty: TxtNom_Fabrica = Empty
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        CODIGO = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If CODIGO <> Empty And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            Txt_Tipoplanilla.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub BUSCA_TIPTRABAJADOR(tipo As Integer)
    On Error GoTo hand
    Select Case tipo
        Case 1:
            strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Txt_Tipoplanilla.Text) & "' and Cod_Fabrica= '" & Txtcod_Fabrica.Text & "' "
            Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
            
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim rs As New ADODB.Recordset
            Set oTipo.oPARENT = Me
            
            If tipo = 2 Then
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%'  and Cod_Fabrica= '" & Txtcod_Fabrica.Text & "'  ORDER BY Descripción"
            Else
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where  Cod_Fabrica= '" & Txtcod_Fabrica.Text & "'  ORDER BY Descripción"
            End If
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If CODIGO <> "" Then
                Txt_Tipoplanilla = Trim(CODIGO)
                Txt_Planilla = Trim(DESCRIPCION)
                txtAño.SetFocus
            End If
            Set oTipo = Nothing
            Set rs = Nothing
                
    End Select
    CODIGO = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Sub Reporte()
    On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim oRs As Recordset
    
    strSQL = "CN_MUESTRA_DATA_PROVISION_VACACIONES '" & Txtcod_Fabrica & "','" & Txt_Tipoplanilla & "', '" & CStr(Val(txtAño)) & "', '" & CStr(bOpcion) & "', 'N', '', '', '', " & CStr(Val(txtImp_Gratificacion.Text))
                                                                                                                                                                          
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos con los" & vbNewLine & "parámetros ingresados...", vbExclamation, "Dpartamento de Sistemas"
        Exit Sub
    End If
    
    Dim sRutaLogo As String
    Dim sTitulo As String
    
    
    strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT): sRutaLogo = CStr(IIf(IsNull(sRutaLogo), Empty, sRutaLogo))
    
    'sTitulo = "PROVISIONES CONTABLES : [" & UCase(Trim(optTipo(bOpcion - 1).Caption)) & Space(1) & Trim(Txt_Planilla.Text) & "] - AÑO " & Trim(txtAño)
    sTitulo = UCase(Trim(TxtNom_Fabrica.Text)) & " : " & UCase(Trim(optTipo(bOpcion - 1).Caption)) & " - " & Trim(Txt_Planilla.Text) & " [AÑO " & Trim(txtAño) & "]"
    
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptProvisionesContables.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", oRs, oRs, sRutaLogo, sTitulo
    Set oo = Nothing
    Exit Sub
    
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub


Public Function FinDelMes(Fecha As Variant) As Date
    If IsDate(Fecha) Then
        FinDelMes = DateAdd("m", 1, Fecha)
        FinDelMes = DateSerial(Year(FinDelMes), Month(FinDelMes), 1)
        FinDelMes = DateAdd("d", -1, FinDelMes)
    End If
End Function


