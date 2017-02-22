VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Comparativo 
   Caption         =   "Comparativo Semanas"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6705
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   6705
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2385
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   6705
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
         Left            =   120
         TabIndex        =   13
         Top             =   1440
         Width           =   6525
         Begin VB.TextBox txtSemana 
            Height          =   300
            Left            =   2640
            TabIndex        =   7
            Top             =   225
            Width           =   750
         End
         Begin VB.TextBox txtAnhioSem 
            Height          =   285
            Left            =   765
            TabIndex        =   6
            Top             =   225
            Width           =   690
         End
         Begin VB.Label lblFecha 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   3600
            TabIndex        =   16
            Top             =   240
            Width           =   2745
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Semana :"
            Height          =   195
            Left            =   1845
            TabIndex        =   15
            Top             =   285
            Width           =   675
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Año:"
            Height          =   195
            Left            =   285
            TabIndex        =   14
            Top             =   285
            Width           =   330
         End
      End
      Begin VB.TextBox Txt_Tipoplanilla 
         Height          =   285
         Left            =   1545
         TabIndex        =   2
         Top             =   615
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2265
         TabIndex        =   3
         Top             =   615
         Width           =   2295
      End
      Begin VB.TextBox Txt_Destipo 
         Height          =   285
         Left            =   2265
         TabIndex        =   5
         Top             =   975
         Width           =   2295
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1545
         TabIndex        =   4
         Top             =   975
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2280
         TabIndex        =   1
         Top             =   270
         Width           =   2265
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   0
         Top             =   270
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   270
         TabIndex        =   12
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Clase Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1065
         Width           =   1125
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   285
         TabIndex        =   10
         Top             =   390
         Width           =   570
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   9
      Top             =   2400
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Comparacion_Semanas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   90
      Top             =   1920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Comparativo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, DESCRIPCION As String, TipoAdd As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Txt_Destipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    Call Busca_Clase(2)
End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Busca_Clase(1)
'    strSQL = "select Descripcion from Rh_Tipos_Concepto_Planilla where Tip_Concepto='" & Txt_Tipo & "'"
'    Txt_Destipo = Trim(DevuelveCampo(strSQL, cCONNECT))
'    dtpAnoMes.SetFocus
'
'    If Txt_Destipo = "" Then
'        MsgBox "Tipo No Existe ........"
'        Txt_Tipo.SetFocus
'        Exit Sub
'    End If
End If
End Sub

Private Sub Txt_Tipoplanilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      If Trim(Me.Txt_Tipoplanilla.Text) = "" Then
          Call Me.BUSCA_TIPTRABAJADOR(3)
      Else
          Call Me.BUSCA_TIPTRABAJADOR(1)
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

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
End If
End Sub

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
    
    Txtcod_Fabrica = ""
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
            Txtcod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            Txt_Tipoplanilla.SetFocus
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
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Txt_Tipoplanilla.Text) & "' and Cod_Fabrica= '" & Txtcod_Fabrica.Text & "' "
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Txt_Tipo.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%'  and Cod_Fabrica= '" & Txtcod_Fabrica.Text & "'  ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where  Cod_Fabrica= '" & Txtcod_Fabrica.Text & "'  ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Txt_Tipoplanilla = Trim(Codigo)
                        Txt_Planilla = Trim(DESCRIPCION)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                      Txt_Tipo.SetFocus
    End Select
    Codigo = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    strSQL = "rh_sm_muestra_comparativo_semana '" & Txtcod_Fabrica & "','" & Txt_Tipoplanilla & "','" & Txt_Tipo & "','" & txtAnhioSem & "','" & txtSemana & "'"

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptComparativo_Semana.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipoplanilla) & "-" & Trim(Txt_Planilla), txtSemana, txtSemana - 1, Txt_Destipo
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub Busca_Clase(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select cod_clase_concepto as Codigo, Descripcion from Rh_Clase_Conceptos_Planilla where cod_fabrica ='" & Txtcod_Fabrica & "' and tip_planilla ='" & Txt_Tipoplanilla & "' and cod_clase_concepto like '%" & Trim(Txt_Tipo) & "%'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select cod_clase_concepto as Codigo, Descripcion from Rh_Clase_Conceptos_Planilla where cod_fabrica ='" & Txtcod_Fabrica & "' and tip_planilla ='" & Txt_Tipoplanilla & "' and Descripcion like '%" & Trim(Txt_Destipo) & "%'"
End If

oTipo.Caption = "Buscar Evento"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Codigo").Width = 1400
oTipo.gexLista.Columns("Descripcion").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    DESCRIPCION = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    Txt_Tipo.Text = Codigo
    Txt_Destipo.Text = DESCRIPCION
    Codigo = "": DESCRIPCION = "": TipoAdd = ""
    txtAnhioSem.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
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
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtSemana.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(DESCRIPCION)
                        Codigo = "": DESCRIPCION = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
   AVANZA 13
End Sub


