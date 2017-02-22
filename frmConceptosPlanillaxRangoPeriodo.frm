VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmConceptosPlanillaxRangoPeriodo 
   Caption         =   "CONSULTA DE CONCEPTO PAGADO EN RANGO DE PERIODO DE PAGO"
   ClientHeight    =   4980
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   ScaleHeight     =   4980
   ScaleWidth      =   7185
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   4215
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   7092
      Begin VB.Frame Frame4 
         Height          =   615
         Left            =   240
         TabIndex        =   24
         Top             =   3480
         Width           =   6735
         Begin VB.TextBox txt_ImpTope 
            Height          =   285
            Left            =   1560
            TabIndex        =   26
            Top             =   240
            Width           =   1815
         End
         Begin VB.Label Label1 
            Caption         =   "Importe Tope:"
            Height          =   255
            Left            =   240
            TabIndex        =   25
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   588
         Left            =   240
         TabIndex        =   21
         Top             =   1920
         Width           =   6732
         Begin VB.TextBox txtAnhioSemF 
            Height          =   285
            Left            =   1560
            TabIndex        =   5
            Top             =   240
            Width           =   690
         End
         Begin VB.TextBox txtSemanaF 
            Height          =   300
            Left            =   3960
            TabIndex        =   6
            Top             =   240
            Width           =   492
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Año Fin :"
            Height          =   192
            Left            =   288
            TabIndex        =   23
            Top             =   288
            Width           =   612
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Mes Fin :"
            Height          =   192
            Left            =   2880
            TabIndex        =   22
            Top             =   288
            Width           =   636
         End
      End
      Begin VB.TextBox Txt_Tipo_Concepto 
         Height          =   300
         Left            =   1560
         TabIndex        =   7
         Top             =   2760
         Width           =   492
      End
      Begin VB.TextBox Txt_Des_Tipo 
         Height          =   300
         Left            =   2040
         TabIndex        =   8
         Top             =   2760
         Width           =   2532
      End
      Begin VB.TextBox Txt_Concepto 
         Height          =   300
         Left            =   1560
         TabIndex        =   9
         Top             =   3120
         Width           =   492
      End
      Begin VB.TextBox Txt_Desconcepto 
         Height          =   300
         Left            =   2040
         TabIndex        =   10
         Top             =   3120
         Width           =   4452
      End
      Begin VB.Frame Frame2 
         Height          =   1095
         Left            =   240
         TabIndex        =   16
         Top             =   120
         Width           =   6732
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1680
            MaxLength       =   1
            TabIndex        =   2
            Top             =   600
            Width           =   420
         End
         Begin VB.TextBox Txt_CodFabrica 
            Height          =   285
            Left            =   1680
            MaxLength       =   3
            TabIndex        =   0
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox Txt_Fabrica 
            Height          =   285
            Left            =   2400
            TabIndex        =   1
            Top             =   240
            Width           =   4188
         End
         Begin VB.Label Txt_Planilla 
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   2280
            TabIndex        =   27
            Top             =   600
            Width           =   2295
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Planilla:"
            Height          =   192
            Left            =   240
            TabIndex        =   18
            Top             =   660
            Width           =   1164
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   240
            TabIndex        =   17
            Top             =   240
            Width           =   570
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
         Height          =   588
         Left            =   240
         TabIndex        =   13
         Top             =   1320
         Width           =   6732
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   3960
            TabIndex        =   4
            Top             =   225
            Width           =   492
         End
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   1560
            TabIndex        =   3
            Top             =   225
            Width           =   690
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Mes Incio :"
            Height          =   192
            Left            =   2880
            TabIndex        =   15
            Top             =   288
            Width           =   756
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Año Inicio  :"
            Height          =   192
            Left            =   288
            TabIndex        =   14
            Top             =   288
            Width           =   804
         End
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Concepto"
         Height          =   192
         Left            =   360
         TabIndex        =   20
         Top             =   2840
         Width           =   1056
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         Height          =   192
         Left            =   360
         TabIndex        =   19
         Top             =   3200
         Width           =   696
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2160
      TabIndex        =   11
      Top             =   4320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmConceptosPlanillaxRangoPeriodo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   3720
      _cx             =   677
      _cy             =   677
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmConceptosPlanillaxRangoPeriodo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub Form_Load()
    Me.txt_ImpTope.Text = "9999999.99"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Txt_CodFabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabrica 1
End If
End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.Txt_Concepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
        Else
            Call Me.BUSCA_CONCEPTO(1)
        End If
    End If

End Sub

Private Sub Txt_Des_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Des_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTO(3)
        Else
            Call Me.BUSCA_TIPOCONCEPTO(2)
        End If
    End If
End Sub

Private Sub Txt_Desconcepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Desconcepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
        Else
            Call Me.BUSCA_CONCEPTO(2)
        End If
    End If
End Sub

Private Sub txt_ImpTope_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.FunctButt1.SetFocus
End If
If Not KeyAscii = 46 Then
    Call SoloNumeros(Me.txt_ImpTope, KeyAscii, False, 0, 9)
End If
End Sub

Private Sub Txt_Tipo_Concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo_Concepto.Text) = "" Then
            Call Me.BUSCA_TIPOCONCEPTO(3)
        Else
            Call Me.BUSCA_TIPOCONCEPTO(1)
        End If
        
    End If
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.txtAnhioSem.Text) <> "" Then Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If

End Sub
Private Sub txtAnhioSemF_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.txtAnhioSemF.Text) <> "" Then Me.txtSemanaF.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSemF, KeyAscii, False, 0, 4)
    End If

End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    txtAnhioSem.SetFocus
End If

End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    txtAnhioSem.SetFocus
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
Private Sub txtSemanaF_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.txtSemanaF.Text) = "" Then
            Call Me.BUSCA_SEMANAF(3)
        Else
            Call Me.BUSCA_SEMANAF(1)
        End If
    Else
        Call SoloNumeros(Me.txtSemanaF, KeyAscii, False, 0, 2)
    End If
End Sub

Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    'Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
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
                        'Me.lblFecha.Caption = Trim(descripcion)
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
End Sub

Public Sub BUSCA_SEMANAF(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSemF.Text & "' AND SEMANA = '" & Me.txtSemanaF.Text & "' order by Fec_Inicio"
                    'Me.lblFechaF.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSemF.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtSemanaF.Text = Trim(codigo)
                        'Me.lblFechaF.Caption = Trim(descripcion)
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtTip_Trabajador = UCase(TxtTip_Trabajador)
        If Trim(Me.TxtTip_Trabajador.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    Me.txtAnhioSem.SetFocus
End If
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.TxtTip_Trabajador.Text) & "' and Cod_Fabrica='001'"
                    Me.Txt_Planilla.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% ' and Cod_Fabrica='002' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla Where  Cod_Fabrica='001' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.TxtTip_Trabajador = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_fabrica='" & Txt_CodFabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_fabrica='" & Txt_CodFabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_fabrica='" & Txt_CodFabrica & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(codigo) <> "" Then
    TxtTip_Trabajador.Text = codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    codigo = "": Descripcion = "": TipoAdd = ""
    
End If

If TxtCod_Trabajador <> "" Then
'    Txt_Apellido_Paterno.SetFocus
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Public Sub BUSCA_TIPOCONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipos_Concepto_Planilla WHERE Tip_Concepto = '" & Trim(Me.Txt_Tipo_Concepto.Text) & "'"
                    Me.Txt_Des_Tipo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    If Me.Txt_Des_Tipo.Text <> "" Then Txt_Concepto.SetFocus
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Tipos_Concepto_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_Tipo.Text) & "%' ORDER BY Tip_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción AS 'Descripción' FROM Rh_Tipos_Concepto_Planilla ORDER BY Tip_Concepto"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo_Concepto = Trim(codigo)
                        Me.Txt_Des_Tipo = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    Txt_Concepto.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub
Public Sub BUSCA_CONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & TxtTip_Trabajador & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' and Cod_Concepto='" & Txt_Concepto & "'"
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    If Me.Txt_Desconcepto.Text <> "" Then FunctButt1.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & TxtTip_Trabajador & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND  Descripción LIKE '%" & Trim(Me.Txt_Desconcepto.Text) & "%' ORDER BY Cod_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & TxtTip_Trabajador & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' "
                        
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Concepto = Trim(codigo)
                        Me.Txt_Desconcepto = Trim(Descripcion)
                        FunctButt1.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
               
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    'strSQL = "RH_SM_CONCEPTO_PLANILLA_RANGO_PERIODO '" &

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptConceptoPagadoRangoPerPagos.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", Txt_CodFabrica, Txt_Fabrica, TxtTip_Trabajador, txtAnhioSem, txtSemana, txtAnhioSemF, txtSemanaF, Txt_Tipo_Concepto, Txt_Des_Tipo, Txt_Concepto, Txt_Desconcepto, cCONNECT, Trim(txt_ImpTope.Text)
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txt_CodFabrica = Trim(Txtcod_Fabrica)
    Me.Txt_Fabrica = Trim(TxtNom_Fabrica)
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
            Txt_CodFabrica = rstAux!COD_FABRICA
            Me.Txt_Fabrica = rstAux!Nom_Fabrica
            Me.TxtTip_Trabajador.SetFocus
            
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
