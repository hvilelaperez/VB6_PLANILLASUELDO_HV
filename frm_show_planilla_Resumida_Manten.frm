VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frm_show_planilla_Resumida_Manten 
   Caption         =   "Planilla Resumida - Mantenimiento"
   ClientHeight    =   3480
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5370
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3480
   ScaleWidth      =   5370
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos De Busqueda"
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
      Height          =   2640
      Left            =   30
      TabIndex        =   4
      Top             =   20
      Width           =   5295
      Begin VB.TextBox Txt_DesClase 
         Height          =   285
         Left            =   2190
         TabIndex        =   11
         Top             =   1080
         Width           =   2895
      End
      Begin VB.TextBox Txt_Clase 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1440
         ScrollBars      =   1  'Horizontal
         TabIndex        =   10
         Top             =   1080
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2190
         TabIndex        =   1
         Top             =   360
         Width           =   2895
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1440
         MaxLength       =   3
         TabIndex        =   0
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox Txt_Tipo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1440
         ScrollBars      =   1  'Horizontal
         TabIndex        =   2
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2190
         TabIndex        =   3
         Top             =   720
         Width           =   2895
      End
      Begin VB.Frame Fra_Anomes 
         Height          =   1095
         Left            =   240
         TabIndex        =   7
         Top             =   1440
         Width           =   4860
         Begin VB.Frame Frame2 
            BorderStyle     =   0  'None
            Height          =   415
            Left            =   120
            TabIndex        =   13
            Top             =   650
            Visible         =   0   'False
            Width           =   4695
            Begin VB.TextBox txtSemana 
               Alignment       =   2  'Center
               Height          =   300
               Left            =   1080
               TabIndex        =   14
               Top             =   0
               Width           =   495
            End
            Begin VB.Label lblFecha 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   1635
               TabIndex        =   16
               Top             =   0
               Width           =   2985
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Semana :"
               Height          =   195
               Left            =   0
               TabIndex        =   15
               Top             =   25
               Width           =   675
            End
         End
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   1200
            TabIndex        =   8
            Top             =   220
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   38076419
            CurrentDate     =   37887
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes"
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   280
            Width           =   630
         End
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   1125
         Width           =   930
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   405
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   765
         Width           =   855
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   17
      Top             =   2820
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frm_show_planilla_Resumida_Manten.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9960
      Top             =   3360
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frm_show_planilla_Resumida_Manten"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public SQL As String
Public Codigo As String
Public Descripcion As String

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
 If KeyCode = 13 Then
        txtSemana.SetFocus
 End If
End Sub

Private Sub Form_Load()
    dtpAnoMes.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Txt_Clase_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Busca_Clase_Planilla(1)
    dtpAnoMes.SetFocus
End If
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            Txt_Clase.Text = "": Txt_DesClase.Text = ""
            Txt_Clase.SetFocus
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
            Txt_Clase.Text = "": Txt_DesClase.Text = ""
            Txt_Clase.SetFocus
        End If
    End If

End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            Txt_Clase.Text = "": Txt_DesClase.Text = ""
            Txt_Clase.SetFocus
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
            Txt_Clase.Text = "": Txt_DesClase.Text = ""
            Txt_Clase.SetFocus
            
        End If
        If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
            Frame2.Visible = True
        Else
            Frame2.Visible = False
        End If
    End If
End Sub


Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% And cod_Fabrica ='" & Txtcod_Fabrica & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
    
    If Len(Txtcod_Fabrica.Text) = 0 Or Len(Txt_Tipo.Text) = 0 Or Len(Txt_Clase.Text) = 0 Then Exit Sub
    
    Set oo = CreateObject("excel.application")
        
    oo.Workbooks.Open App.Path & "\RptPlanillaDetalladaMant.xltm"
    
    vNum_Corre = 0: vMensual = "S"
    
    If Txt_Tipo = "O" And Len(Trim(txtSemana)) > 0 Then
       vMensual = "N"
       strSQL = "SELECT Num_Corre_Planilla FROM RH_PLANILLA_MENSUAL_DETALLE WHERE Tip_Planilla='" & Txt_Tipo & "' and Ano = '" & dtpAnoMes.Year & "' AND SEMANA = '" & txtSemana.Text & "'"
       vNum_Corre = Trim(DevuelveCampo(strSQL, cCONNECT))
    End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", Txtcod_Fabrica, Txt_Tipo, Format(dtpAnoMes.Value, "yyyy"), Format(dtpAnoMes.Value, "mm"), Txt_Clase.Text, vNum_Corre, vMensual, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
End If
End Sub
Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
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
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.dtpAnoMes.Year & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & dtpAnoMes.Year & "' order by Fec_Inicio"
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


Sub Busca_Clase_Planilla(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
   oTipo.sQuery = "select cod_clase_planilla as Codigo, Descripcion_Clase_Planilla as Descripcion from Rh_Clases_Planilla where flg_status_vigente='S' and Flg_Quincena='N' and Flg_Planilla_Mesual='N' and cod_clase_planilla like '%" & Trim(Txt_Clase) & "%'"
   If Txt_Tipo.Text <> "O" Then
      oTipo.sQuery = "select cod_clase_planilla as Codigo, Descripcion_Clase_Planilla as Descripcion from Rh_Clases_Planilla where flg_status_vigente='S' and Flg_Quincena='N' and Flg_Planilla_Mesual_Semanal='N' and cod_clase_planilla like '%" & Trim(Txt_Clase) & "%'"
   End If
ElseIf Tipo = 2 Then
   oTipo.sQuery = "select cod_clase_planilla as Codigo, Descripcion_Clase_Planilla as Descripcion from Rh_Clases_Planilla where flg_status_vigente='S' and Flg_Quincena='N' and Flg_Planilla_Mesual='N' and Descripcion_Clase_Planilla like '%" & Trim(Txt_DesClase) & "%'"
   If Txt_Tipo.Text <> "O" Then
      oTipo.sQuery = "select cod_clase_planilla as Codigo, Descripcion_Clase_Planilla as Descripcion from Rh_Clases_Planilla where flg_status_vigente='S' and Flg_Quincena='N' and Flg_Planilla_Mesual_Semanal='N' and Descripcion_Clase_Planilla like '%" & Trim(Txt_Destipo) & "%'"
   End If
End If
 
oTipo.Caption = "Buscar Clase Planilla"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Codigo").Width = 1400
oTipo.gexLista.Columns("Descripcion").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    Txt_Clase.Text = Codigo
    Txt_DesClase.Text = Descripcion
    Codigo = "": Descripcion = "": TipoAdd = ""
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

