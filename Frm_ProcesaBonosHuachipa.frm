VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_ProcesaBonosHuachipa 
   Caption         =   "Cálculo de Bonos Huachipa"
   ClientHeight    =   3075
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7410
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3075
   ScaleWidth      =   7410
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "REPORTE"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   30
      TabIndex        =   7
      Top             =   1680
      Width           =   7305
      Begin VB.TextBox txtCodArea 
         Height          =   285
         Left            =   1350
         TabIndex        =   9
         Top             =   330
         Width           =   795
      End
      Begin VB.TextBox txtDesArea 
         Height          =   285
         Left            =   2160
         TabIndex        =   8
         Top             =   330
         Width           =   4725
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   4020
         TabIndex        =   11
         Top             =   690
         Width           =   2850
         _ExtentX        =   5027
         _ExtentY        =   900
         Custom          =   $"Frm_ProcesaBonosHuachipa.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1400
         ControlHeigth   =   490
         ControlSeparator=   10
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Area :"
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
         Index           =   4
         Left            =   270
         TabIndex        =   10
         Top             =   360
         Width           =   540
      End
   End
   Begin VB.Frame fraItem 
      Caption         =   "PROCESO"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1545
      Left            =   30
      TabIndex        =   2
      Top             =   60
      Width           =   7320
      Begin VB.TextBox TxtCod_Fabrica 
         Height          =   285
         Left            =   1350
         MaxLength       =   3
         TabIndex        =   1
         Top             =   330
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2100
         TabIndex        =   4
         Top             =   330
         Width           =   2295
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   315
         Left            =   1350
         TabIndex        =   0
         Top             =   705
         Width           =   1290
         _ExtentX        =   2275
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
         CustomFormat    =   "yyyy MMM"
         Format          =   123338755
         CurrentDate     =   37273
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   3990
         TabIndex        =   6
         Top             =   900
         Width           =   2850
         _ExtentX        =   5027
         _ExtentY        =   900
         Custom          =   $"Frm_ProcesaBonosHuachipa.frx":0090
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1400
         ControlHeigth   =   490
         ControlSeparator=   10
      End
      Begin VB.Label lblStatus 
         Alignment       =   2  'Center
         BackColor       =   &H80000007&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1350
         TabIndex        =   13
         Top             =   1140
         Width           =   1725
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Estado :"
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
         Index           =   1
         Left            =   270
         TabIndex        =   12
         Top             =   1140
         Width           =   705
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fábrica :"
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
         Left            =   270
         TabIndex        =   5
         Top             =   375
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año - Mes :"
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
         Index           =   0
         Left            =   270
         TabIndex        =   3
         Top             =   765
         Width           =   990
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_ProcesaBonosHuachipa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public Codigo As String
Public Descripcion As String

Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    Me.FunctButt1.FunctionsUser = sSeguridad
    Me.FunctButt2.FunctionsUser = sSeguridad
    
    dtpAnoMes.Value = Date
    Call BuscaFabrica(1)
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If TxtCod_Fabrica <> "" Then
            dtpAnoMes.SetFocus
        End If
    End If
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    TxtCod_Fabrica = Trim(TxtCod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = TxtCod_Fabrica
    Select Case Opcion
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
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                TxtCod_Fabrica.Enabled = False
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

Private Sub txtCodArea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodArea.Text) = "" Then
            Call Me.BUSCA_AREA(3)
        Else
            Call Me.BUSCA_AREA(1)
        End If
    End If
End Sub

Private Sub txtDesArea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_AREA(2)
    End If
End Sub

Public Sub BUSCA_AREA(Tipo As Integer)
    Select Case Tipo
    Case 1:
        strSQL = "SELECT A.RH_Des_Area as 'Descripción' FROM RH_CAP_AREA A INNER JOIN PRECOTEX_TEXTIL..TX_USUARIO_AREA_BONOS_PROD B ON A.RH_Cod_Area = B.RH_Cod_Area WHERE B.Cod_Usuario = '" & vusu & "' AND A.RH_Cod_Area = '" & Trim(Me.txtCodArea.Text) & "' ORDER BY A.RH_Des_Area"
        Me.txtDesArea.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me
        
        If Tipo = 2 Then
            oTipo.sQuery = "SELECT A.RH_Cod_Area as 'Código', A.RH_Des_Area as 'Descripción' FROM RH_CAP_AREA A INNER JOIN PRECOTEX_TEXTIL..TX_USUARIO_AREA_BONOS_PROD B ON A.RH_Cod_Area = B.RH_Cod_Area WHERE B.Cod_Usuario = '" & vusu & "' AND A.RH_Des_Area LIKE '%" & Trim(Me.txtDesArea.Text) & "%' ORDER BY A.RH_Cod_Area"
        Else
            oTipo.sQuery = "SELECT A.RH_Cod_Area as 'Código', A.RH_Des_Area as 'Descripción' FROM RH_CAP_AREA A INNER JOIN PRECOTEX_TEXTIL..TX_USUARIO_AREA_BONOS_PROD B ON A.RH_Cod_Area = B.RH_Cod_Area WHERE B.Cod_Usuario = '" & vusu & "' ORDER BY A.RH_Des_Area"
        End If
        
        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtCodArea.Text = Trim(Codigo)
            Me.txtDesArea.Text = Trim(Descripcion)
            Codigo = "": Descripcion = ""
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Call Reporte
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "PROCESAR"
            Call Procesar_Bono
        Case "ESTADO"
            Call StatusBono
    End Select
End Sub

Sub Procesar_Bono()
    Dim Con As New ADODB.Connection
    Dim sEstado As String
    
    On Error GoTo Fin
    
    strSQL = "SELECT FLG_ESTADO FROM PRECOTEX_TEXTIL..TX_INDICADORES_PRODUCCION WHERE COD_FABRICA = '" & TxtCod_Fabrica.Text & "' AND ANO = '" & Format(dtpAnoMes, "yyyy") & "' AND MES = '" & Format(dtpAnoMes, "mm") & "'"
    sEstado = DevuelveCampo(strSQL, cCONNECT)
    
    If sEstado = "O" Then
        strSQL = "EXEC PRECOTEX_TEXTIL..UP_PROCESA_BONO_OPERARIO_HUACHIPA '" & TxtCod_Fabrica.Text & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & vusu & "'"
        ExecuteSQL cCONNECT, strSQL
        
        MsgBox "Se Procesó Correctamente", vbInformation + vbOKOnly, "Sistemas"
    Else
        MsgBox "Falta Ingresar Indicadores de Producción", vbExclamation + vbOKOnly, "Sistemas"
    End If

    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub

Private Sub StatusBono()
On Error GoTo errStatus
Dim vStatus As String

vStatus = DevuelveCampo("SELECT FLG_STATUS FROM PRECOTEX_TEXTIL..Cf_Control_Status_Bono_Huachipa WHERE ANO='" & Format(dtpAnoMes, "yyyy") & "' AND MES ='" & Format(dtpAnoMes, "mm") & "'", cCONNECT)

If vStatus = "P" Then
   If MsgBox("Esta Seguro de  ::: CERRAR :::  el Calculo de Bonos del Mes " & Format(dtpAnoMes, "yyyy") & "-" & Format(dtpAnoMes, "mm") & "??", vbQuestion + vbYesNo, Me.Caption) = vbYes Then
      strSQL = "UPDATE PRECOTEX_TEXTIL..Cf_Control_Status_Bono_Huachipa SET FLG_STATUS='C' WHERE ANO='" & Format(dtpAnoMes, "yyyy") & "' AND MES ='" & Format(dtpAnoMes, "mm") & "'"
      ExecuteSQL cCONNECT, strSQL
      MsgBox "Proceso culminado...", vbInformation, Me.Caption
   End If
ElseIf vStatus = "C" Then
   If MsgBox("Esta Seguro de  ::: ABRIR :::  el Calculo de Bonos del Mes " & Format(dtpAnoMes, "yyyy") & "-" & Format(dtpAnoMes, "mm") & "??", vbQuestion + vbYesNo, Me.Caption) = vbYes Then
      strSQL = "UPDATE PRECOTEX_TEXTIL..Cf_Control_Status_Bono_Huachipa SET FLG_STATUS='P' WHERE ANO='" & Format(dtpAnoMes, "yyyy") & "' AND MES ='" & Format(dtpAnoMes, "mm") & "'"
      ExecuteSQL cCONNECT, strSQL
      MsgBox "Proceso culminado...", vbInformation, Me.Caption
   End If
ElseIf vStatus = "L" Then
   MsgBox "No es posible Cambiar el Status del Bono del Mes " & Format(dtpAnoMes, "yyyy") & "-" & Format(dtpAnoMes, "mm"), vbInformation, Me.Caption
End If

lblStatus.Caption = DevuelveCampo("select CASE WHEN FLG_STATUS='P' THEN 'P-PROCESADO' WHEN FLG_STATUS='C' THEN 'C-CERRADA' WHEN FLG_STATUS='L' THEN 'L-LISTA' ELSE '' END from PRECOTEX_TEXTIL..Cf_Control_Status_Bono_Huachipa where ano='" & Format(dtpAnoMes, "yyyy") & "' and mes ='" & Format(dtpAnoMes, "mm") & "'", cCONNECT)

Exit Sub
errStatus:
    MsgBox err.Description, vbCritical, "Status Bono"
End Sub

Private Sub Reporte()
    Dim oo As Object
    Dim strSQL As String
    Dim oRs As New Recordset
    Dim oRsT As New Recordset
    Dim oRsD As New Recordset
    Dim Periodo As String
    Dim Produccion_Mensual_KG As Double
    Dim Valorizado_Mensual As Double
    Dim Porc_Reproceso_Tinto As Double
    Dim Porc_Reproceso_Acabados_Tinto As Double
    Dim Porc_Despacho_Obs_Tinto As Double
    Dim Porc_Reproceso As Double
    Dim Porc_Despacho_Obs_Acabados As Double
    Dim Porc_Despacho_Parciales As Double
    Dim Porc_Calidad As Double
    Dim TarifaProd As Double
    Dim Tarifa_PorcRepTinto As Double
    Dim Tarifa_PorcRepAcabadoTinto As Double
    Dim Tarifa_Porc_Reproceso As Double
    Dim Tarifa_Porc_Calidad As Double
    Dim Tarifa_Categoria1y2 As Double
    Dim Tarifa_Categoria3y4 As Double
    
On Error GoTo ErrorImpresion
    
    If txtCodArea.Text = "" Then
        MsgBox "Seleccione Area", vbInformation + vbOKOnly, "Sistemas"
        txtCodArea.SetFocus
        Exit Sub
    End If
    
    If txtCodArea = "430000" Or txtCodArea = "771000" Or txtCodArea = "774001" Then
        
        strSQL = "EXEC PRECOTEX_TEXTIL..RH_MUESTRA_TARIFAS_BONO_PROD_HUACHIPA_DIA_CAT '" & Trim(txtCodArea.Text) & "'"
        Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
        
        strSQL = "EXEC PRECOTEX_TEXTIL..RH_MUESTRA_TARIFAS_BONO_PROD_HUACHIPA_DIA '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "', '" & Trim(txtCodArea.Text) & "'"
        Set oRsT = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If oRsT.RecordCount = 0 Then
            MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
            Exit Sub
        End If
        
        strSQL = "RH_MUESTRA_BONO_MENSUAL_OPERARIO_HUACHIPA '" & TxtCod_Fabrica.Text & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "', '" & Trim(txtCodArea.Text) & "'"
        Set oRsD = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If oRsD.RecordCount = 0 Then
            MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
            Exit Sub
        End If
        
        Periodo = Format(dtpAnoMes, "yyyy") + " - " + Format(dtpAnoMes, "mm")
        Set oo = CreateObject("excel.application")
        
        If txtCodArea = "774001" Then
            oo.Workbooks.Open App.Path & "\RptBonos_Huachipa_Almacen_Tela.XLT"
            oo.Visible = True
            oo.DisplayAlerts = False
            oo.Run "REPORTE", oRsD, oRs, oRsT, cCONNECT, txtCodArea.Text, txtDesArea.Text, Periodo
        Else
            oo.Workbooks.Open App.Path & "\RptBonos_Huachipa_Tejeduria.XLT"
            oo.Visible = True
            oo.DisplayAlerts = False
            oo.Run "REPORTE", oRsD, oRsT, cCONNECT, txtCodArea.Text, txtDesArea.Text, Periodo
        End If

        oRs.Close
        oRsD.Close
        oRsT.Close
        Set oRs = Nothing
        Set oRsD = Nothing
        Set oRsT = Nothing
        
    Else
        strSQL = "SELECT * FROM PRECOTEX_TEXTIL..TX_INDICADORES_PRODUCCION WHERE COD_FABRICA = '" & TxtCod_Fabrica.Text & "' AND ANO = '" & Format(dtpAnoMes, "yyyy") & "' AND MES = '" & Format(dtpAnoMes, "mm") & "' AND RH_COD_AREA = '" & Trim(txtCodArea.Text) & "'"
        Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If oRs.RecordCount = 0 Then
            MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
            Exit Sub
        Else
            Produccion_Mensual_KG = oRs!Produccion_Mensual_KG
            Valorizado_Mensual = oRs!Valorizado_Mensual
            Porc_Reproceso_Tinto = oRs!Porc_Reproceso_Tinto
            Porc_Reproceso_Acabados_Tinto = oRs!Porc_Reproceso_Acabados_Tinto
            Porc_Despacho_Obs_Tinto = oRs!Porc_Despacho_Obs_Tinto
            Porc_Reproceso = oRs!Porc_Reproceso
            Porc_Despacho_Obs_Acabados = oRs!Porc_Despacho_Obs_Acabados
            Porc_Despacho_Parciales = oRs!Porc_Despacho_Parciales
            Porc_Calidad = oRs!Porc_Calidad
        End If
            
        strSQL = "EXEC PRECOTEX_TEXTIL..RH_DEVUELVE_TARIFAS_BONO_PROD_HUACHIPA '" & TxtCod_Fabrica.Text & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "', '" & Trim(txtCodArea.Text) & "'"
        Set oRsT = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If oRsT.RecordCount > 0 Then
            TarifaProd = oRsT!TarifaProd
            Tarifa_PorcRepTinto = oRsT!Tarifa_PorcRepTinto
            Tarifa_PorcRepAcabadoTinto = oRsT!Tarifa_PorcRepAcabadoTinto
            Tarifa_Porc_Reproceso = oRsT!Tarifa_Porc_Reproceso
            Tarifa_Porc_Calidad = oRsT!Tarifa_Porc_Calidad
        End If
        
        strSQL = "EXEC PRECOTEX_TEXTIL..RH_DEVUELVE_TARIFAS_BONO_PROD_HUACHIPA '" & TxtCod_Fabrica.Text & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "', '" & Trim(txtCodArea.Text) & "','1'"
        Set oRsT = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If oRsT.RecordCount > 0 Then
            Tarifa_Categoria1y2 = oRsT!TarifaProd
            Tarifa_Porc_Reproceso = oRsT!Tarifa_Porc_Reproceso
        End If
        
        strSQL = "EXEC PRECOTEX_TEXTIL..RH_DEVUELVE_TARIFAS_BONO_PROD_HUACHIPA '" & TxtCod_Fabrica.Text & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "', '" & Trim(txtCodArea.Text) & "','3'"
        Set oRsT = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If oRsT.RecordCount > 0 Then
            Tarifa_Categoria3y4 = oRsT!TarifaProd
            Tarifa_Porc_Reproceso = oRsT!Tarifa_Porc_Reproceso
        End If
        
        strSQL = "RH_MUESTRA_BONO_MENSUAL_OPERARIO_HUACHIPA '" & TxtCod_Fabrica.Text & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "', '" & Trim(txtCodArea.Text) & "'"
        Set oRsD = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If oRsD.RecordCount = 0 Then
            MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
            Exit Sub
        End If
        
        Periodo = Format(dtpAnoMes, "yyyy") + " - " + Format(dtpAnoMes, "mm")
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open App.Path & "\RptBonos_Huachipa.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "REPORTE", oRsD, cCONNECT, txtCodArea.Text, txtDesArea.Text, Periodo, Produccion_Mensual_KG, Valorizado_Mensual, Porc_Reproceso_Tinto, Porc_Reproceso_Acabados_Tinto, Porc_Despacho_Obs_Tinto, Porc_Reproceso, Porc_Despacho_Obs_Acabados, Porc_Despacho_Parciales, Porc_Calidad, TarifaProd, Tarifa_PorcRepTinto, Tarifa_PorcRepAcabadoTinto, Tarifa_Porc_Reproceso, Tarifa_Porc_Calidad, Tarifa_Categoria1y2, Tarifa_Categoria3y4
        
        oRs.Close
        oRsD.Close
        oRsT.Close
        Set oRs = Nothing
        Set oRsD = Nothing
        Set oRsT = Nothing
    End If

    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox err.Description, vbCritical, "Impresion"
End Sub

Private Sub dtpAnoMes_Change()
    lblStatus.Caption = DevuelveCampo("select CASE WHEN FLG_STATUS='P' THEN 'P-PROCESADO' WHEN FLG_STATUS='C' THEN 'C-CERRADA' WHEN FLG_STATUS='L' THEN 'L-LISTA' ELSE '' END from PRECOTEX_TEXTIL..Cf_Control_Status_Bono_Huachipa where ano='" & Format(dtpAnoMes, "yyyy") & "' and mes ='" & Format(dtpAnoMes, "mm") & "'", cCONNECT)
End Sub

