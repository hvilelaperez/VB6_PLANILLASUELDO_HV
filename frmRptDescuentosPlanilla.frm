VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmRptDescuentosPlanilla 
   Caption         =   "Reporte de Descuentos Planilla"
   ClientHeight    =   3285
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6840
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3285
   ScaleWidth      =   6840
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos De Búsqueda"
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
      Height          =   2565
      Left            =   30
      TabIndex        =   10
      Top             =   30
      Width           =   6765
      Begin VB.TextBox Txt_Desconcepto 
         Height          =   300
         Left            =   2010
         TabIndex        =   6
         Top             =   1440
         Width           =   2295
      End
      Begin VB.TextBox Txt_Concepto 
         Height          =   300
         Left            =   1260
         TabIndex        =   5
         Top             =   1440
         Width           =   735
      End
      Begin VB.TextBox Txt_CorrePlanilla 
         Height          =   285
         Left            =   1260
         TabIndex        =   4
         Top             =   1050
         Width           =   3045
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2010
         TabIndex        =   1
         Top             =   300
         Width           =   2295
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1260
         MaxLength       =   3
         TabIndex        =   0
         Top             =   300
         Width           =   735
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1260
         ScrollBars      =   1  'Horizontal
         TabIndex        =   2
         Top             =   690
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2010
         TabIndex        =   3
         Top             =   690
         Width           =   2295
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   645
         Left            =   180
         TabIndex        =   15
         Top             =   1770
         Visible         =   0   'False
         Width           =   2895
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   1380
            TabIndex        =   16
            Top             =   225
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   106758147
            CurrentDate     =   37887
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes"
            Height          =   195
            Left            =   300
            TabIndex        =   17
            Top             =   270
            Width           =   630
         End
      End
      Begin VB.Frame fraSemana 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   180
         TabIndex        =   11
         Top             =   1770
         Visible         =   0   'False
         Width           =   6405
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2160
            TabIndex        =   8
            Top             =   240
            Width           =   750
         End
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   525
            TabIndex        =   7
            Top             =   240
            Width           =   690
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3000
            TabIndex        =   14
            Top             =   240
            Width           =   3225
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1365
            TabIndex        =   13
            Top             =   285
            Width           =   675
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   45
            TabIndex        =   12
            Top             =   285
            Width           =   330
         End
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Concepto :"
         Height          =   195
         Left            =   180
         TabIndex        =   21
         Top             =   1470
         Width           =   780
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla:"
         Height          =   195
         Left            =   180
         TabIndex        =   20
         Top             =   1095
         Width           =   975
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   345
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla:"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   735
         Width           =   900
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3960
      TabIndex        =   9
      Top             =   2670
      Width           =   2850
      _ExtentX        =   5027
      _ExtentY        =   900
      Custom          =   $"frmRptDescuentosPlanilla.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   2550
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRptDescuentosPlanilla"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public codigo As String
Public Descripcion As String

Private Sub Form_Load()
    dtpAnoMes.Value = DateAdd("m", -1, Date)
    BuscaFabrica 1
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Concepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
        Else
            Call Me.BUSCA_CONCEPTO(1)
        End If
        If fraSemana.Visible = True Then txtAnhioSem.SetFocus
    End If
End Sub

Private Sub Txt_CorrePlanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCAPLANILLA
        Txt_Concepto.SetFocus
    End If
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_TIPTRABAJADOR(2)
        
        If Txtcod_Fabrica = "001" And UCase(Txt_Tipo) = "O" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
        End If
        Txt_CorrePlanilla.SetFocus
    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
            If Fra_Anomes.Visible = True Then dtpAnoMes.SetFocus
            If Fra_Anomes.Visible = False Then Txt_CorrePlanilla.SetFocus
        End If
        
        If Txtcod_Fabrica = "001" And UCase(Txt_Tipo) = "O" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
        Else
            Fra_Anomes.Visible = True
            fraSemana.Visible = False
        End If
        Txt_CorrePlanilla.Text = ""
        Txt_CorrePlanilla.Tag = ""
        Txt_CorrePlanilla.SetFocus
    End If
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
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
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

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' And cod_Fabrica ='" & Txtcod_Fabrica & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    If Txtcod_Fabrica = "001" Then
                        If fraSemana.Visible = True Then txtAnhioSem.SetFocus
                    Else
                        If Fra_Anomes.Visible = True Then dtpAnoMes.SetFocus
                    End If

    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Public Sub BUSCAPLANILLA()
Dim sAno As String
Dim sMes As String

If Txtcod_Fabrica = "001" And UCase(Txt_Tipo) = "O" Then
    sAno = txtAnhioSem
    sMes = txtSemana
Else
    sAno = Format(dtpAnoMes, "yyyy")
    sMes = Format(dtpAnoMes, "mm")
End If

On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
       oTipo.sQuery = "select distinct b.Cod_Clase_Planilla,b.Descripcion_Clase_Planilla As Clase " & _
                      "from rh_planilla_Mensual_Cabecera A inner join rh_clases_planilla b " & _
                      "on A.Cod_Clase_Planilla=B.Cod_Clase_Planilla " & _
                      "where COD_FABRICA='" & Txtcod_Fabrica.Text & "' and TIP_PLANILLA='" & Txt_Tipo & "' " & _
                      "order by b.Cod_Clase_Planilla"
       oTipo.Cargar_Datos
       oTipo.Show 1
       If codigo <> "" Then
          Me.Txt_CorrePlanilla.Tag = Trim(codigo)
          Me.Txt_CorrePlanilla = Trim(Descripcion)
       End If
         Set oTipo = Nothing
         Set Rs = Nothing
    codigo = ""
    Descripcion = ""
    FunctButt1.SetFocus
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Public Sub BUSCA_CONCEPTO(Tipo As Integer)
Dim Sflg As String
Sflg = "S"
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Txt_Tipo.Text & "' AND Tip_Concepto= '4' and Cod_Concepto='" & Txt_Concepto & "' AND Flg_Modificable='" & Sflg & "'"
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & Txt_Tipo.Text & "','4'"
                    Else
                        oTipo.sQuery = "RH_MUESTRA_CONCEPTOS_TAREO_AUTORIZADOS_POR_USUARIO '" & vusu & " ','" & Txt_Tipo.Text & "','4'"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Concepto = Trim(codigo)
                        Me.Txt_Desconcepto = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    codigo = ""
    Descripcion = ""
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtSemana.SetFocus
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
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                        strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                        Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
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

Private Sub Reporte()
    Dim oo As Object
    Dim strSQL As String
    Dim sMes As String
    Dim TipoPanilla As String
    Dim SemanaIni As String
    Dim AnioIni As String
    Dim MesIni As String
    Dim Periodo As String
    Dim oRsR As New Recordset
    
    On Error GoTo ErrorImpresion

    If Trim(Txtcod_Fabrica) = "" Then
        MsgBox "Debe seleccionar Fábrica"
        Txtcod_Fabrica.SetFocus
        Exit Sub
    End If
    
    If Trim(Txt_Tipo) = "" Then
        MsgBox "Debe seleccionar Tipo Planilla"
        Txt_Tipo.SetFocus
        Exit Sub
    End If
           
    If Txt_Tipo = "O" Then
        If Trim(txtAnhioSem) = "" Then
            MsgBox "Debe Ingresar Año"
            txtAnhioSem.SetFocus
            Exit Sub
        End If
        If Trim(txtSemana) = "" Then
            MsgBox "Debe Ingresar Semana"
            txtSemana.SetFocus
            Exit Sub
        End If
    End If
    
    If Trim(Txt_CorrePlanilla) = "" Then
        MsgBox "Debe Seleccionar Clase Planilla"
        Txt_CorrePlanilla.SetFocus
        Exit Sub
    End If
    
    If Trim(Txt_Concepto) = "" Then
        MsgBox "Debe Seleccionar Concepto"
        Txt_Concepto.SetFocus
        Exit Sub
    End If
    
    TipoPanilla = Txt_CorrePlanilla.Tag
    
    If UCase(Txt_Tipo) = "O" Then
        AnioIni = txtAnhioSem.Text
        MesIni = txtSemana.Text
        
        SemanaIni = txtAnhioSem.Text & txtSemana.Text
        Periodo = "SEMANA " & txtSemana.Text & " " & "(" & lblFecha & ")"
    Else
        AnioIni = Format(dtpAnoMes, "yyyy")
        MesIni = Format(dtpAnoMes, "mm")
        
        SemanaIni = Format(dtpAnoMes, "yyyy") & Format(dtpAnoMes, "mm")
        Periodo = "MES " & MesIni
    End If
    
    strSQL = "RH_DESCUENTOS_PLANILLA_POR_CONCEPTO '" & Txt_Tipo & "','" & TipoPanilla & "','" & SemanaIni & "','" & Txt_Concepto & "'"
    
    Set oRsD = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRsD.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Set oRsR = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptDescuentosPlanilla.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", oRsR, Trim(Txt_Planilla), Periodo, Trim(Txt_Concepto), Trim(TxtNom_Fabrica)
    
    Exit Sub

ErrorImpresion:

    Set oo = Nothing

    MsgBox err.Description, vbCritical, "Impresion"

End Sub
