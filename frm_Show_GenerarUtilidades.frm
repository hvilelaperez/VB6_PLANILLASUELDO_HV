VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frm_Show_GenerarUtilidades 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Generacion De Utilidades"
   ClientHeight    =   5280
   ClientLeft      =   1290
   ClientTop       =   1170
   ClientWidth     =   9930
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5280
   ScaleWidth      =   9930
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraTareo 
      BorderStyle     =   0  'None
      Caption         =   "Carga Tareo Utilidades"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1395
      Left            =   2213
      TabIndex        =   8
      Top             =   2190
      Visible         =   0   'False
      Width           =   5505
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   165
         TabIndex        =   11
         Top             =   795
         Width           =   375
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   555
         TabIndex        =   10
         Top             =   795
         Width           =   2595
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   420
         Left            =   3240
         TabIndex        =   9
         Top             =   630
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   741
         Custom          =   $"frm_Show_GenerarUtilidades.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   400
         ControlSeparator=   10
      End
      Begin VB.Shape Shape1 
         Height          =   1365
         Left            =   0
         Top             =   0
         Width           =   5505
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CARGA DE TAREO DE UTILIDADES"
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
         Left            =   120
         TabIndex        =   15
         Top             =   120
         Width           =   2580
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "TIPO TRABAJADOR"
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
         Left            =   150
         TabIndex        =   12
         Top             =   555
         Width           =   1500
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   1  'Opaque
         Height          =   405
         Left            =   0
         Top             =   0
         Width           =   5505
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   0
      TabIndex        =   2
      Top             =   -60
      Width           =   9885
      Begin VB.CommandButton cmdBuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&BUSCAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   8580
         Picture         =   "frm_Show_GenerarUtilidades.frx":0092
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   240
         Width           =   1005
      End
      Begin VB.TextBox TxtNom_Fabrica 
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
         Left            =   930
         TabIndex        =   5
         Top             =   435
         Width           =   3480
      End
      Begin VB.TextBox Txtcod_Fabrica 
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
         Left            =   210
         MaxLength       =   3
         TabIndex        =   4
         Top             =   435
         Width           =   705
      End
      Begin VB.CheckBox Cckano 
         BackColor       =   &H00E0E0E0&
         Caption         =   "AÑO DE CALCULO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4440
         TabIndex        =   3
         Top             =   210
         Value           =   1  'Checked
         Width           =   1680
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   315
         Left            =   4440
         TabIndex        =   6
         Top             =   435
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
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
         CustomFormat    =   "yyyy"
         Format          =   111280131
         CurrentDate     =   37887
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "FABRICA"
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
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   705
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   660
      Left            =   1680
      TabIndex        =   0
      Top             =   4020
      Width           =   6585
      _ExtentX        =   11615
      _ExtentY        =   1111
      Custom          =   $"frm_Show_GenerarUtilidades.frx":0194
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   600
      ControlSeparator=   10
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   630
      Left            =   1710
      TabIndex        =   1
      Top             =   4650
      Width           =   6585
      _ExtentX        =   11615
      _ExtentY        =   1111
      Custom          =   $"frm_Show_GenerarUtilidades.frx":032C
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   600
      ControlSeparator=   10
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2925
      Left            =   0
      TabIndex        =   13
      Top             =   1050
      Width           =   9885
      _ExtentX        =   17436
      _ExtentY        =   5159
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "frm_Show_GenerarUtilidades.frx":04FB
      Column(2)       =   "frm_Show_GenerarUtilidades.frx":05C3
      FormatStylesCount=   6
      FormatStyle(1)  =   "frm_Show_GenerarUtilidades.frx":0667
      FormatStyle(2)  =   "frm_Show_GenerarUtilidades.frx":079F
      FormatStyle(3)  =   "frm_Show_GenerarUtilidades.frx":084F
      FormatStyle(4)  =   "frm_Show_GenerarUtilidades.frx":0903
      FormatStyle(5)  =   "frm_Show_GenerarUtilidades.frx":09DB
      FormatStyle(6)  =   "frm_Show_GenerarUtilidades.frx":0A93
      ImageCount      =   0
      PrinterProperties=   "frm_Show_GenerarUtilidades.frx":0B73
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   150
      Top             =   4110
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frm_Show_GenerarUtilidades"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String

Public sCod_ClasePlanilla As String

Private strSQL As String

Private Sub Form_Load()
    On Error GoTo SALTO_ERROR
    Dim sSeguridad  As String
    Dim sSeguridad1  As String
    
    dtpAnoMes.Enabled = True
    dtpAnoMes.Value = DateAdd("yyyy", -1, Date)
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name): FunctButt2.FunctionsUser = sSeguridad
    sSeguridad1 = get_botones1(Me, vper, vemp, Me.Name): FunctButt3.FunctionsUser = sSeguridad
    
    Call BuscaFabrica(1)
    Exit Sub
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

'Private Sub Command1_Click()
'    data_boleta_hialpesa_Empleados
'End Sub

Private Sub Cckano_Click()
    If Cckano.Value = 0 Then
        dtpAnoMes.Enabled = False
    Else
        dtpAnoMes.Enabled = True
    End If
End Sub

Private Sub cmdBuscar_Click()
    Call Mostrar
End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        KeyAscii = 0
        FunctButt1.SetFocus
    End If
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            With Frm_Adicionar_Utilidad
                .scod_Fabrica = Txtcod_Fabrica
                .sAccion = "I"
                .Show 1
            End With
            Set Frm_Adicionar_Utilidad = Nothing
            Call Mostrar
            
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            With Frm_Adicionar_Utilidad
                .sAccion = "U"
                .txtano = GridEX1.Value(GridEX1.Columns("Ano").Index)
                .scod_Fabrica = Txtcod_Fabrica
                .txtimporte = GridEX1.Value(GridEX1.Columns("Imp_utilidad_soles").Index)
                .txtano.Enabled = False
                .Show 1
            End With
            Call Mostrar
            Set Frm_Adicionar_Utilidad = Nothing
            
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call ELIMINAR
            Call Mostrar
             
        Case "GENERAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call Generar
            Call Mostrar
            
        Case "REVERSION"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call REVERTIR
            Call Mostrar
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "CARGAR TAREO"
            If GridEX1.RowCount = 0 Then Exit Sub
            fraTareo.Visible = True
            Txt_Tipo.SetFocus
    
        Case "DETALLE"
            If GridEX1.RowCount = 0 Then Exit Sub
            With Frm_Detalle_Utilidades
                .scod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
                .SANO = GridEX1.Value(GridEX1.Columns("Ano").Index)
                .sEmpresa = Trim(TxtNom_Fabrica.Text)
                .sTipo = "3"
                .Mostrar
                .Show 1
            End With
            Set Frm_Detalle_Utilidades = Nothing
        Case "CHEQUE"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call Reporte
        Case "PASE PLANILLA"
            With Frm_Plantilla_Utilidad
                .SANO = GridEX1.Value(GridEX1.Columns("Ano").Index)
                .scod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
                .Show 1
            End With
            Set Frm_Plantilla_Utilidad = Nothing
        
'        Case "PASPLANPAGANT"
'            'NOMBRE DEL BOTON : Pase Planilla Pago a&nticipado
'            With Frm_Plantilla_Utilidad
'                .SANO = GridEX1.Value(GridEX1.Columns("Ano").Index)
'                .scod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
'                .TipoPaseTemporal = True
'                .Show 1
'            End With
'            Set Frm_Plantilla_Utilidad = Nothing
        
        Case "IMPRIMIR"
           Call Reporte
                    
        Case "IMPRIMIR1"
           Call Reporte1
    End Select
End Sub

Private Sub ELIMINAR()
    On Error GoTo SALTO_ERROR
    Dim sTit As String
    
    sTit = "Desea Eliminar La Utilidad"
    
    If MsgBox("Desea Eliminar La Utilidad", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    strSQL = "EXEC RH_agregar_Utilidades 'E','" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("Num_dias_efectivos").Index) & "','" & GridEX1.Value(GridEX1.Columns("Imp_utilidad_soles").Index) & "'"
    ExecuteSQL cCONNECT, strSQL
    Call Mostrar
    Exit Sub
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            On Error GoTo Hand
    
            If MsgBox("Esta seguro de realizar la carga", vbInformation + vbYesNo, "AVISO") = vbYes Then
                strSQL = "EXEC RH_Cargar_Tareo_Utilidades '" & Trim(GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Ano").Index)) & "','" & Trim(Txt_Tipo.Text) & "'"
                'Call ExecuteSQL(cCONNECT, strSQL)
                If ExecuteSQL(cCONNECT, strSQL) = -1 Then
                    Call Mostrar
                    fraTareo.Visible = False
                    Txt_Tipo.Text = ""
                    Txt_Planilla = ""
                    MsgBox "La carga se realizo exitosamente", vbInformation, "Carga Utilidades"
                End If
            End If
            Exit Sub
Hand:
    ErrorHandler Err, "Cargar_Utilidades"
        Case "CANCELAR"
            Txt_Tipo.Text = ""
            Txt_Planilla = ""
            fraTareo.Visible = False
    End Select
End Sub

Sub Mostrar()
    Dim strSQL As String
    On Error GoTo Fin
    
    If Cckano.Value = 1 Then
        strSQL = "RH_Cabecera_Utilidades '" & Txtcod_Fabrica & "','" & Format(dtpAnoMes, "yyyy") & "','" & vusu & "'"
    Else
        strSQL = "RH_Cabecera_Utilidades '" & Txtcod_Fabrica & "','','" & vusu & "'"
    End If
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    'GridEX1.Columns("Num_Corre_Planilla").Width = 0
    GridEX1.FrozenColumns = 4
    
    GridEX1.Columns("Cod_fabrica").Width = 800
    GridEX1.Columns("Cod_fabrica").Caption = "CodFabrica"
    GridEX1.Columns("Cod_fabrica").HeaderAlignment = jgexAlignCenter
      
    GridEX1.Columns("Ano").Width = 600
    GridEX1.Columns("Ano").Caption = "Año"
    GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("num_dias_efectivos").Width = 0
    GridEX1.Columns("num_dias_efectivos").Caption = "NumDiasEfectivos"
    GridEX1.Columns("num_dias_efectivos").HeaderAlignment = jgexAlignCenter
   
    GridEX1.Columns("imp_utilidad_soles").Width = 1500
    GridEX1.Columns("imp_utilidad_soles").Caption = "ImpUtilidadSoles"
    GridEX1.Columns("imp_utilidad_soles").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("num_trabajadores").Width = 1500
    GridEX1.Columns("num_trabajadores").Caption = "numTrabajadores"
    GridEX1.Columns("num_trabajadores").HeaderAlignment = jgexAlignCenter
   
    GridEX1.Columns("imp_total_remuneraciones_percibidas").Width = 1500
    GridEX1.Columns("imp_total_remuneraciones_percibidas").Caption = "ImpTotalRemuneracionesPercibidas"
    GridEX1.Columns("imp_total_remuneraciones_percibidas").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("flg_status").Width = 600
    GridEX1.Columns("flg_status").Caption = "Estado"
    GridEX1.Columns("flg_status").HeaderAlignment = jgexAlignCenter
    
    GridEX1.SetFocus
    Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Generar()
    On Error GoTo Hand

    If MsgBox("Desea Generar Planilla...?", vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
    strSQL = "RH_Calculador_Utilidades '" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
   
    MsgBox "Se Genero Con Exito ..", vbInformation, Me.Caption
    Exit Sub
Hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "GENERAR PLANILLA"
End Sub


Sub REVERTIR()
    On Error GoTo Hand
    
    If MsgBox("Desea Revertir Planilla...?", vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
    strSQL = "EXEC RH_Revierte_Calculo_Utilidades '" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    Exit Sub
Hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "GENERAR PLANILLA"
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
        End If
        If Txt_Tipo <> "" Then FunctButt4.SetFocus
  End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        cmdBuscar.SetFocus
    End If
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
    On Error GoTo Hand
    Select Case Tipo
        Case 1:
            strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
            Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
             Dim oTipo As New frmBusqGeneral
             Dim rs As New ADODB.Recordset
             Set oTipo.oPARENT = Me
             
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
             End If
             Set oTipo = Nothing
             Set rs = Nothing
             FunctButt4.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    Exit Sub
Hand:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub


Private Sub BuscaFabrica(opcion As Integer)
    Dim sField As String
    Dim iRows As Long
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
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


Function IMPRIMIR_DOCSALIDA() As Boolean
    Dim strSQL As String
    Dim sNomPartida As String
    
    ilin = 0
    Set oPrint = New clsPrintFile
    IMPRIMIR_DOCSALIDA = False
    Close #1
    If GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" Then
        Open "C:\PAGHABEM.txt" For Output As #1
    Else
        Open "C:\PAGHABOB.txt" For Output As #1
    End If
    sNomPartida = IMPRIME_CAB_DOCSALIDA
    IMPRIME_DET_DOCSALIDA sNomPartida
    
    Close #1
    'If GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" Then
    '    Open "C:\PAGHABEM.txt" For Output As #1
    'Else
    '    Open "C:\PAGHABOB.txt" For Output As #1
    'End If
    'oPrint.SendPrint "c:\Boleta.txt"
    Set oPrint = Nothing
    IMPRIMIR_DOCSALIDA = True
End Function

Function IMPRIME_CAB_DOCSALIDA() As String
    Dim RsPro As ADODB.Recordset, rs As ADODB.Recordset
    Dim strCadena As String
    Dim varDescripcion As String
    Dim sOrden As String
    Dim iespacios As Long

    Set RsPro = New ADODB.Recordset
    RsPro.ActiveConnection = cCONNECT
    RsPro.CursorLocation = adUseClient
    RsPro.CursorType = adOpenStatic
    strSQL = "rh_Genera_Archivo_Telecredito '1','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
    "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
    
    RsPro.Open strSQL
      
    strCadena = RsPro!constante & RsPro!Tipo_Registro & RsPro!Tipo_Pago & RsPro!Tipo_Producto & RsPro!nro_Cuenta_corriente & RsPro!cuenta_maestra
    strCadena = strCadena + RsPro!Moneda + RsPro!Digi_Control + Space(6) + RsPro!Moneda1 + RsPro!importe + Format(Day(RsPro!Fecha), "00") + Format(Month(RsPro!Fecha), "00") + Format(Year(RsPro!Fecha), "0000") + Space(35) + RTrim(RsPro!NTotal_Registro) + RTrim(RsPro!TIPO_TELECREDITO) + Space(15) + "1"

    Plin strCadena
End Function


Sub IMPRIME_DET_DOCSALIDA(sNomPartida As String)
    Dim rs As ADODB.Recordset
    Dim Rsdes As ADODB.Recordset
    Dim RsPatr As ADODB.Recordset
    Dim varNroReg As Integer
    Dim NroReg As Integer
    Dim NumTotReg As Integer
    Dim strCadena As String
    Dim StrTotal As String
    Dim varObserv As Integer
    Dim varObserv1 As String
    Dim I As Integer
    Dim iMaxLen As Integer
    Dim varDescripcion As String
    Dim vFila As Integer
    Dim vExcede As Integer
    Dim sDescripcion As String, sUnd As String
    
    Set rs = New ADODB.Recordset
    rs.ActiveConnection = cCONNECT
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenStatic

    strSQL = "rh_Genera_Archivo_Telecredito '" & "2" & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & _
                                         "','" & vusu & _
                                         "','" & ComputerName & "'"
    rs.Open strSQL
    If rs.RecordCount Then
        rs.MoveFirst
        For I = 1 To rs.RecordCount
            strCadena = Space(1) & rs!TIP_DETALLE_REGISTRO & rs!TIP_DETALLE_PRODUCTO & _
            AlExp(rs!Cod_Cuenta_Deposito, 14) & rs!Control & Space(6) & AlExp(rs!Nombre_Empleador, 40) & rs!Moneda & AlExp(rs!importe, 15) & Space(40) & rs!Flag_Nota_Abono & rs!TipoDoc & AlExp(rs!Nro, 12) & rs!Flag_Validad
            Plin strCadena
            rs.MoveNext
        Next I
        'Plin " "
        'Plin " "
    End If
End Sub


Sub Telecredito()
   On Error GoTo Hand
   If MsgBox("Desea Generar El Telecredito...?", vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
   Call IMPRIMIR_DOCSALIDA
   Exit Sub
   
Hand:
    SALVAR_CABECERA = False
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Sub Reporte()
    On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim Valor As String
    
    strSQL = "RH_Utilidades_Detalle '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "'"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptDetalleUtilidades.XLT"

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index), GridEX1.Value(GridEX1.Columns("ano").Index), TxtNom_Fabrica.Text, strSQL, cCONNECT
    Set oo = Nothing
    
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Sub Reporte1()
    On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim Valor As String
    
    strSQL = "RH_Participacion_Utilidades '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "'"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptParticipacionUtilidades.XLT"

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index), GridEX1.Value(GridEX1.Columns("ano").Index), TxtNom_Fabrica.Text, strSQL, cCONNECT
    Set oo = Nothing
    
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Function GENERAR_ARCHIVO() As Boolean
    ilin = 0
    'Set oPrint = New clsPrintFile
    GENERAR_ARCHIVO = False
    Close #1
    'Open "C:\PAGHAB.DAT" For Output As #1
    Open "A:\PAGHAB.DAT" For Output As #1
    Call GENERA_CABECERA
    Call GENERA_DETALLE
    
    Close #1
    'oPrint.SendPrint "c:\Boleta.txt"
    'Set oPrint = Nothing
    GENERAR_ARCHIVO = True
    
    MsgBox "Archivo generado satisfactoriamente", vbInformation, "Generacion Archivo Planilla"
End Function


Sub GENERA_CABECERA()
    Dim RsPro As ADODB.Recordset
    Dim strCadena As String

    Set RsPro = New ADODB.Recordset
    RsPro.ActiveConnection = cCONNECT
    RsPro.CursorLocation = adUseClient
    RsPro.CursorType = adOpenStatic
    
    strSQL = "rh_Genera_Archivo_Pagos_Disco '" & "1" & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & _
                                         "','" & vusu & _
                                         "','" & ComputerName & "'"
    RsPro.Open strSQL
      
    strCadena = RsPro!Tipo_Registro & TxtCliente.Text & RsPro!nro_Cuenta_corriente & RsPro!cuenta_maestra & RsPro!Nom_Fabrica
    strCadena = strCadena & RsPro!check_sum & RsPro!Moneda1 & RsPro!importe & Format(dtpFechaPago, "dd") & Format(dtpFechaPago, "mm")

    Plin strCadena
End Sub

Sub GENERA_DETALLE()
    Dim rs As ADODB.Recordset
    Dim strCadena As String
    Dim I As Integer

    Set rs = New ADODB.Recordset
    rs.ActiveConnection = cCONNECT
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenStatic

    strSQL = "rh_Genera_Archivo_Pagos_Disco '" & "2" & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
                                         "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & _
                                         "','" & vusu & _
                                         "','" & ComputerName & "'"
    rs.Open strSQL
    If rs.RecordCount Then
        rs.MoveFirst
        For I = 1 To rs.RecordCount
            strCadena = "4" & TxtCliente.Text & Mid(rs!Cod_Cuenta_Deposito, 1, 3) & "00" & Mid(rs!Cod_Cuenta_Deposito, 4, 11) & AlExp(rs!Nombre_Empleador, 36) & _
                        rs!Moneda & AlExp(rs!importe, 15) & Space(4)
            Plin strCadena
            rs.MoveNext
        Next I
        Plin " "
        Plin " "
    End If
End Sub

Sub data_boleta_hialpesa_Empleados()
    Dim Cadena As String
    Dim I As Long
    Dim vTrabajador As String
    Dim rs As New ADODB.Recordset
    Dim vNumFilas_Boleta As Integer
    
    Tipo_Impresion = False
    vTrabajador = ""
    vNumFilas_Boleta = 50
    ContaFilas_Boleta = 20

    Set rs = GetRecordset(cCONNECT, "rh_genera_boleta_hialpesa 'E','002','37'")
    
    Set oPrint = New clsPrintFile
    Close #1
    Open "c:\BOLETA.txt" For Output As #1
    'Plin Chr(27) + "@"
    Plin Chr(27) & "C" & Chr(51)

    rs.MoveFirst
    If rs.RecordCount Then
        For I = 1 To rs.RecordCount
            ilin = 0
            Total_Ingresos = 0
            Total_egresos = 0
            Total_Aportes = 0
            
            Plin Chr(15) & " "
            If vTrabajador <> Trim(rs!Codigo) Then
                  Cadena = " "         'If vTrabajador <> "" Then
                  '       Plin " "
                  '       Plin Chr(12)
                  'End If
                    
                     'ilin = 0
                  '   Plin " "
                     Plin " "
                     Plin " "
                     Plin " "
                     Plin Space(20) & RPad(Trim(rs!DCategoria), 35, " ") & Space(25) & MonthName(rs!Mes) & Space(15) & RTrim(rs!Ano)
                     Plin " "
                     Plin Space(3) & Trim(rs!Codigo) & Space(10) & RPad(Trim(rs!trabajador), 35, " ") & Space(12) & rs!fec_ingreso & Space(12) & rs!des_ocupacion
                     'Plin " "
                     Plin " "
                     Plin " "
                     Plin RPad(Trim(rs!autogenerado), 20, " ") & Space(5) & RPad(Trim(rs!cod_cuspp), 18, " ") & RPad(Trim(rs!Categoria), 8, " ") & Space(7) & AlExp(rs!sueldo_Mensual, 8) & Space(3) & AlExp(rs!Cod_Cuenta_Deposito, 15) & Space(3) & "CREDITO"
                     Plin " "
                     Plin " "
                     Plin " "
                     Plin RPad(Trim(rs!fec_cese), 10, " ") & Space(8) & RPad(Trim(rs!Desafp), 25, " ") & Space(19) & RTrim(rs!cod_Cencost)
                     Plin " "
                     Plin " "
                     Plin " "
                     Plin " "
                     Plin " "
            End If
            vcod_trabajador = Trim(rs!Codigo)
        
            Do While (vcod_trabajador = "" Or vcod_trabajador = UCase(rs!Codigo))
                ContaFilas_Boleta = ContaFilas_Boleta + 1
                If rs!concepto = "301" Then
                    Plin " "
                End If
                If rs!concepto = "501" Then
                    Plin " "
                End If
                If Left(rs!concepto, 1) = "1" Then
                    If RTrim(rs!concepto) = "101" Then
                        Plin Space(3) & RPad(Trim(rs!Des_Concepto), 38, " ") & Space(0) & RTrim(Str(rs!Dias)) & " DIAS-" & LTrim(Str(rs!horas)) & Space(3) & AlExp(rs!importe, 10)
                    Else
                        Plin Space(3) & RPad(Trim(rs!Des_Concepto), 38, " ") & Space(0) & IIf(AlExp(rs!horas, 9) = 0, Space(9), AlExp(rs!horas, 9)) & Space(6) & AlExp(rs!importe, 10)
                    End If
                    
                    Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(rs!importe), 0, rs!importe))
                End If
                           
                If Left(rs!concepto, 1) = "2" Or Left(rs!concepto, 1) = "3" Or Left(rs!concepto, 1) = "4" Then
                    Plin Space(3) & RPad(Trim(rs!Des_Concepto), 40, " ") & Space(30) & AlExp(rs!importe, 10)
                    Total_egresos = Total_egresos + CDbl(IIf(IsNull(rs!importe), 0, rs!importe))
                End If
                If Left(rs!concepto, 1) = "5" Then
                   Plin Space(3) & RPad(Trim(rs!Des_Concepto), 40, " ") & Space(47) & AlExp(rs!importe, 10)
                   Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(rs!importe), 0, rs!importe))
                End If
                
                vcod_trabajador = UCase(rs!Codigo)
                rs.MoveNext
                            
                If rs.EOF Then
                    Exit Do
                End If
                If vcod_trabajador = UCase(rs!Codigo) Then
                    I = I + 1
                End If
            Loop
        
            Plin " "
            Plin " "
            Plin Space(3) & "TOTAL GENERAL                                          " & AlExp(CDbl(Total_Ingresos), 8) & Space(9) & AlExp(CDbl(Total_egresos), 8) & Space(9) & AlExp(CDbl(Total_Aportes), 8)
            Plin " "
            Plin " "
            Plin " "
            Plin Space(55) & "  NETO A PAGAR                         " & CDbl(Total_Ingresos) - CDbl(Total_egresos)
            
            For Aux = ilin To (vNumFilas_Boleta - 4)
                Plin " "
            Next
            Plin Chr(12)
        
        
'        If ilin > vNumFilas_Boleta Then
'            Plin Chr(12)
'            Tipo_Impresion = False
'        Else
'            If Tipo_Impresion = False Then
'                For Aux = ilin To (vNumFilas_Boleta - 1)
'                    Plin " "
'                Next
'                Tipo_Impresion = True
'                Plin Chr(12)
'                Tipo_Impresion = False
'            End If
'        End If
        
            If rs.EOF Then
                Exit For
            End If
        Next
    Close #1
    oPrint.SendPrint "c:\BOLETA.txt"
    Set oPrint = Nothing
    
    ContaFilas_Boleta = 20
    vcod_trabajador = ""
    NetoaPagar = 0
    End If
End Sub
