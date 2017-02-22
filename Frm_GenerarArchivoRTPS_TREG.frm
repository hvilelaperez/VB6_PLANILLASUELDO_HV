VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_GenerarArchivoRTPS_TREG 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Generación de Interfases de T-Registro"
   ClientHeight    =   4035
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9405
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4035
   ScaleWidth      =   9405
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   675
      Left            =   60
      TabIndex        =   5
      Top             =   0
      Width           =   9270
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1110
         TabIndex        =   0
         Top             =   225
         Width           =   495
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1650
         TabIndex        =   1
         Top             =   225
         Width           =   2235
      End
      Begin MSComCtl2.DTPicker dtpAnoMesIni 
         Height          =   330
         Left            =   5235
         TabIndex        =   2
         Top             =   210
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   582
         _Version        =   393216
         Format          =   36569091
         CurrentDate     =   37887
      End
      Begin MSComCtl2.DTPicker dtpAnoMesFin 
         Height          =   330
         Left            =   7800
         TabIndex        =   12
         Top             =   225
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   582
         _Version        =   393216
         Format          =   36569091
         CurrentDate     =   37887
      End
      Begin VB.Label Label3 
         Caption         =   "Fecha Final :"
         Height          =   255
         Left            =   6765
         TabIndex        =   13
         Top             =   260
         Width           =   1005
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla :"
         Height          =   195
         Left            =   90
         TabIndex        =   8
         Top             =   260
         Width           =   945
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha Inicio :"
         Height          =   255
         Left            =   4110
         TabIndex        =   6
         Top             =   260
         Width           =   1020
      End
   End
   Begin VB.Frame frArchivos 
      Caption         =   "Seleccionar las Estructuras Requeridas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2475
      Left            =   60
      TabIndex        =   4
      Top             =   720
      Width           =   9270
      Begin VB.OptionButton OptSinVinculo 
         Caption         =   "Activar sin Vinculo Laborar a Trabajador Cesado (Estructura 11)"
         Height          =   300
         Left            =   225
         TabIndex        =   14
         Top             =   1890
         Width           =   5430
      End
      Begin VB.OptionButton OptModificacion 
         Caption         =   "Información de Modificación de Trabajador (Estructura 5 y 11)"
         Height          =   300
         Left            =   240
         TabIndex        =   11
         Top             =   1440
         Width           =   4695
      End
      Begin VB.OptionButton OptBaja 
         Caption         =   "Información de Baja de Trabajador (Estructura 11)"
         Height          =   300
         Left            =   240
         TabIndex        =   10
         Top             =   960
         Width           =   3975
      End
      Begin VB.OptionButton OptAlta 
         Caption         =   "Información de Alta de Trabajador (Estructura 4,5,11,17,29 y 30)"
         Height          =   300
         Left            =   240
         TabIndex        =   9
         Top             =   480
         Width           =   5295
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   " - "
         Height          =   195
         Left            =   5295
         TabIndex        =   7
         Top             =   4200
         Width           =   135
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2220
      TabIndex        =   3
      Top             =   3330
      Width           =   4770
      _ExtentX        =   8414
      _ExtentY        =   900
      Custom          =   $"Frm_GenerarArchivoRTPS_TREG.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6630
      Top             =   10710
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_GenerarArchivoRTPS_TREG"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public codigo      As String
Public Descripcion As String
Public sruc As String

Private Sub Form_Load()
    sruc = getRUC("001")
    dtpAnoMesIni.Value = Date
    dtpAnoMesFin.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
   Select Case ActionName
    Case "GENERAR"
                 
        If OptAlta.Value = True Then
            Generar_Alta
        ElseIf OptBaja.Value = True Then
            Generar_Baja
        ElseIf OptModificacion.Value = True Then
            Generar_Modificacion
        ElseIf OptSinVinculo.Value = True Then
            Generar_SinVinculo
        End If
        
    Case "IMPRIMIR"
    
        If OptAlta.Value = True Then
            Exportar_Alta
        ElseIf OptBaja.Value = True Then
            Exportar_Baja
        ElseIf OptModificacion.Value = True Then
            Exportar_Modificacion
        ElseIf OptSinVinculo.Value = True Then
            Exportar_SinVinculo
        End If
        
    Case "SALIR"
        Unload Me
   End Select

End Sub

Sub Generar_Alta()
On Error GoTo errx
Dim mRs As ADODB.Recordset

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_04_DATOS_TRABAJADOR_Y_OTROS '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Open "C:\CargaMasiva\RP_" + sruc + ".ide" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_05_DATOS_TRABAJADOR '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".tra" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_11_DATOS_PERIODOS '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".per" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_17_ESTABLECIMIENTO_DONDE_LABORA_TRABAJADOR '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".est" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_29_ESTUDIOS_CONCLUIDOS '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".edu" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_30_DATOS_CUENTA_ABONO_REMUNERACIONES '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".cta" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Call MsgBox("Archivos Generados Correctamente... " & vbCrLf & "Ubicación : C:\CargaMasiva\RP_" & sruc, vbInformation, "Generacion RTPS")

Exit Sub
errx:
    'errores err.Number
  ErrorHandler err, "Generacion Interfases"
End Sub

Sub Generar_Modificacion()
On Error GoTo errx
Dim mRs As ADODB.Recordset

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_04_DATOS_TRABAJADOR_Y_OTROS_MODIFICACION '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".ide" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_05_DATOS_TRABAJADOR_MODIFICACION '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".tra" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_11_DATOS_PERIODOS_MODIFICACION '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".per" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1


Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_17_ESTABLECIMIENTO_DONDE_LABORA_TRABAJADOR_MODIFICACION '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".est" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_29_ESTUDIOS_CONCLUIDOS_MODIFICACION '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".edu" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_30_DATOS_CUENTA_ABONO_REMUNERACIONES_MODIFICACION '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".cta" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Call MsgBox("Archivos Generados Correctamente... " & vbCrLf & "Ubicación : C:\CargaMasiva\RP_" & sruc, vbInformation, "Generacion RTPS")

Exit Sub
errx:
    'errores err.Number
  ErrorHandler err, "Generacion Interfases"
End Sub

Sub Generar_SinVinculo()
On Error GoTo errx
Dim mRs As ADODB.Recordset

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_11_DATOS_PERIODOS_SIN_VINCULO '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
Open "C:\CargaMasiva\RP_" + sruc + ".per" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Call MsgBox("Archivo Generado Correctamente... " & vbCrLf & "Ubicación : C:\CargaMasiva\RP_" & sruc, vbInformation, "Generacion RTPS")

Exit Sub
errx:
    'errores err.Number
  ErrorHandler err, "Generacion Interfases"
End Sub


Sub Generar_Baja()
On Error GoTo errx
Dim mRs As ADODB.Recordset

Set mRs = GetRecordset(cCONNECT, "EXEC RH_TREGISTRO_PLAME_11_DATOS_PERIODOS_BAJA '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','T'")
If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Open "C:\CargaMasiva\RP_" + sruc + ".per" For Output As #1
Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing
Close #1

Call MsgBox("Archivos Generados Correctamente... " & vbCrLf & "Ubicación : C:\CargaMasiva\RP_" & sruc, vbInformation, "Generacion RTPS")

Exit Sub
errx:
    'errores err.Number
  ErrorHandler err, "Generacion Interfases"
End Sub

Function getRUC(ByVal Cod_Fabrica As String)
Dim sruc As String
    sruc = Trim(DevuelveCampo("select num_ruc from tg_empresa where cod_fabrica = '" & Cod_Fabrica & "'", cCONNECT))
    getRUC = sruc
End Function

Sub Exportar_Baja()
On Error GoTo ErrorImpresion
Dim TITULO As String
Dim Ruta As String
Dim Rs As ADODB.Recordset

    TITULO = "INFORMACIÓN DE BAJA DE TRABAJADOR (E-11 PERIODOS)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_11_DATOS_PERIODOS_BAJA '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
Sub Exportar_Alta()
On Error GoTo ErrorImpresion
Dim TITULO As String
Dim Ruta As String
Dim Rs As ADODB.Recordset

    TITULO = "INFORMACIÓN DE ALTA DE TRABAJADOR (E-4 DATOS PERSONALES)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_04_DATOS_TRABAJADOR_Y_OTROS '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
    TITULO = "INFORMACIÓN DE ALTA DE TRABAJADOR (E-5 DATOS DEL TRABAJADOR)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_05_DATOS_TRABAJADOR '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
    TITULO = "INFORMACIÓN DE ALTA DE TRABAJADOR (E-11 PERIODOS)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_11_DATOS_PERIODOS '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
    TITULO = "INFORMACIÓN DE ALTA DE TRABAJADOR (E-17 ESTABLECIMIENTOS)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_17_ESTABLECIMIENTO_DONDE_LABORA_TRABAJADOR '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
    TITULO = "INFORMACIÓN DE ALTA DE TRABAJADOR (E-29 ESTUDIOS CONCLUIDOS)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_29_ESTUDIOS_CONCLUIDOS '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
    TITULO = "INFORMACIÓN DE ALTA DE TRABAJADOR (E-30 DATOS DE CUENTA DE ABONO DE REMUNERACIONES)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_30_DATOS_CUENTA_ABONO_REMUNERACIONES '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
Sub Exportar_Modificacion()
On Error GoTo ErrorImpresion
Dim TITULO As String
Dim Ruta As String
Dim Rs As ADODB.Recordset
   
    TITULO = "INFORMACIÓN DE ALTA DE TRABAJADOR (E-5 DATOS DEL TRABAJADOR)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_05_DATOS_TRABAJADOR_MODIFICACION '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
    TITULO = "INFORMACIÓN DE ALTA DE TRABAJADOR (E-11 PERIODOS)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_11_DATOS_PERIODOS_MODIFICACION '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub Exportar_SinVinculo()
On Error GoTo ErrorImpresion
Dim TITULO As String
Dim Ruta As String
Dim Rs As ADODB.Recordset
    
    TITULO = "INFORMACIÓN DE ACTIVAR TRABAJADOR SIN VINCULO LABORAR (E-11 PERIODOS)"
    strSQL = "EXEC RH_TREGISTRO_PLAME_11_DATOS_PERIODOS_SIN_VINCULO '001','" & Txt_Tipo.Text & "','" & dtpAnoMesIni.Value & "','" & dtpAnoMesFin.Value & "','X'"
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Ruta = App.Path & "\RptLista.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.DisplayAlerts = False
    oo.Run "reporte", TITULO, Rs, vemp
    oo.Visible = True
    Set oo = Nothing
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        If Txt_Tipo <> "" Then dtpAnoMesIni.SetFocus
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

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand

    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='001'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='001' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='001' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    FunctButt1.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

