VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Detalle_Semanal 
   Caption         =   "Detalle Conceptos"
   ClientHeight    =   4125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7605
   LinkTopic       =   "Form1"
   ScaleHeight     =   4125
   ScaleWidth      =   7605
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2280
      TabIndex        =   11
      Top             =   3480
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Detalle_Semanal.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3375
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   7575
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
         Height          =   825
         Left            =   240
         TabIndex        =   18
         Top             =   1320
         Width           =   7005
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   765
            TabIndex        =   5
            Top             =   225
            Width           =   690
         End
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2640
            TabIndex        =   6
            Top             =   225
            Width           =   750
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   285
            TabIndex        =   21
            Top             =   285
            Width           =   330
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1845
            TabIndex        =   20
            Top             =   285
            Width           =   675
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3600
            TabIndex        =   19
            Top             =   240
            Width           =   3225
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1095
         Left            =   240
         TabIndex        =   14
         Top             =   120
         Width           =   6975
         Begin VB.TextBox Txt_Fabrica 
            Height          =   285
            Left            =   1995
            TabIndex        =   15
            Top             =   240
            Width           =   3945
         End
         Begin VB.TextBox Txt_CodFabrica 
            Height          =   285
            Left            =   1275
            MaxLength       =   3
            TabIndex        =   0
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2595
            TabIndex        =   4
            Top             =   555
            Width           =   3345
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1755
            MaxLength       =   4
            TabIndex        =   3
            Top             =   555
            Width           =   780
         End
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1275
            MaxLength       =   1
            TabIndex        =   2
            Top             =   555
            Width           =   420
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
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   240
            TabIndex        =   16
            Top             =   660
            Width           =   810
         End
      End
      Begin VB.TextBox Txt_Desconcepto 
         Height          =   300
         Left            =   2280
         TabIndex        =   10
         Top             =   2640
         Width           =   2175
      End
      Begin VB.TextBox Txt_Concepto 
         Height          =   300
         Left            =   1680
         TabIndex        =   9
         Top             =   2640
         Width           =   615
      End
      Begin VB.TextBox Txt_Des_Tipo 
         Height          =   300
         Left            =   2280
         TabIndex        =   8
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox Txt_Tipo_Concepto 
         Height          =   300
         Left            =   1680
         TabIndex        =   7
         Top             =   2280
         Width           =   615
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         Height          =   195
         Left            =   480
         TabIndex        =   13
         Top             =   2640
         Width           =   690
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Concepto"
         Height          =   195
         Left            =   480
         TabIndex        =   12
         Top             =   2280
         Width           =   1050
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6600
      Top             =   3720
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Detalle_Semanal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Label10_Click()

End Sub



Private Sub Txt_CodFabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        TxtTip_Trabajador.SetFocus
    End If
    
End If

End Sub


Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txt_CodFabrica = Trim(Txt_CodFabrica)
    Txt_Fabrica = Trim(Txt_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txt_CodFabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & Txt_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    Txt_Fabrica = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodFabrica = rstAux!COD_FABRICA
            Txt_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                Txt_CodFabrica.Enabled = False
                Txt_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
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

Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtSemana.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
End Sub



Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtTip_Trabajador = UCase(TxtTip_Trabajador)
    If TxtTip_Trabajador = "" Then
        Exit Sub
    Else
        TxtCod_Trabajador.SetFocus
    End If
End If
End Sub
Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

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
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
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
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Tipos_Concepto_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_Tipo.Text) & "%' ORDER BY Tip_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción AS 'Descripción' FROM Rh_Tipos_Concepto_Planilla ORDER BY Tip_Concepto"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo_Concepto = Trim(Codigo)
                        Me.Txt_Des_Tipo = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    Txt_Concepto.SetFocus
    End Select
    Codigo = ""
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
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & TxtTip_Trabajador & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND  Descripción LIKE '%" & Trim(Me.Txt_Desconcepto.Text) & "%' ORDER BY Cod_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & TxtTip_Trabajador & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' "
                        
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Concepto = Trim(Codigo)
                        Me.Txt_Desconcepto = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    FunctButt1.SetFocus
               
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    strSQL = "Rh_Sm_Muestra_Conceptos_AnoSemana '" & Txt_CodFabrica & "','" & TxtTip_Trabajador & "','" & txtAnhioSem & "','" & txtSemana & "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "'"

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptDetalle_Conceptos_AnoSemana.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQL, cCONNECT, Txt_CodFabrica & "-" & Trim(Txt_Fabrica.Text), Trim(TxtTip_Trabajador) & "-" & Trim(Txt_Planilla), txtAnhioSem
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

