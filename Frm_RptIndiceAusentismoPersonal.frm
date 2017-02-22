VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_RptIndiceAusentismoPersonal 
   Caption         =   "Reporte de Ausentismo de Personal"
   ClientHeight    =   2550
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4920
   LinkTopic       =   "Form1"
   ScaleHeight     =   2550
   ScaleWidth      =   4920
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1830
      Left            =   30
      TabIndex        =   5
      Top             =   0
      Width           =   4845
      Begin VB.CheckBox Chk_Cesados 
         Caption         =   "Incluir Cesados"
         Height          =   255
         Left            =   3270
         TabIndex        =   12
         Top             =   1440
         Width           =   1395
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1545
         MaxLength       =   3
         TabIndex        =   0
         Top             =   270
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2280
         TabIndex        =   7
         Top             =   270
         Width           =   2295
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2280
         TabIndex        =   6
         Top             =   615
         Width           =   2295
      End
      Begin VB.TextBox Txt_Tipoplanilla 
         Height          =   285
         Left            =   1545
         TabIndex        =   1
         Top             =   615
         Width           =   735
      End
      Begin MSComCtl2.DTPicker dtpFechaIni 
         Height          =   285
         Left            =   1530
         TabIndex        =   2
         Top             =   1020
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   503
         _Version        =   393216
         Format          =   129761283
         CurrentDate     =   37887
      End
      Begin MSComCtl2.DTPicker dtpFechaFin 
         Height          =   285
         Left            =   1530
         TabIndex        =   3
         Top             =   1395
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         Format          =   129761283
         CurrentDate     =   37887
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Final"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1410
         Width           =   825
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Inicial"
         Height          =   195
         Left            =   255
         TabIndex        =   10
         Top             =   1035
         Width           =   900
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Empresa :"
         Height          =   195
         Left            =   255
         TabIndex        =   9
         Top             =   300
         Width           =   705
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   225
         TabIndex        =   8
         Top             =   645
         Width           =   855
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1230
      TabIndex        =   4
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_RptIndiceAusentismoPersonal.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1890
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RptIndiceAusentismoPersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String, strSQLRes As String, strSQLDet As String, strSQLResCar As String
Public Codigo As String, Descripcion As String, TipoAdd As String

Private Sub Form_Load()
    dtpFechaIni.Value = Date
    dtpFechaFin.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Call Reporte
    Case "SALIR"
        Unload Me
    End Select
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
                        Txt_Planilla = Trim(Descripcion)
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
    Dim Dias As Double
    Dim sCesados As String
    
    If Txtcod_Fabrica = "" Then
        MsgBox "Seleccione Empresa", vbInformation, "Aviso"
        Txtcod_Fabrica.SetFocus
        Exit Sub
    End If
    
    If Txt_Tipoplanilla = "" Then
        MsgBox "Seleccione Tipo de Planilla", vbInformation, "Aviso"
        Txt_Tipoplanilla.SetFocus
        Exit Sub
    End If
    
    If dtpFechaIni.Value = dtpFechaFin.Value Then
        Dias = 1
    Else
        Dias = DateDiff("d", dtpFechaIni.Value, dtpFechaFin.Value)
    End If
    
    If Chk_Cesados.Value = 1 Then sCesados = "S" Else sCesados = "N"
        
    strSQLRes = "EXEC RH_MUESTRA_INDICE_AUSENTISMO '" & Txtcod_Fabrica & "','" & Txt_Tipoplanilla & "','R','" & dtpFechaIni.Value & "','" & dtpFechaFin.Value & "','" & sCesados & "'"
    strSQLDet = "EXEC RH_MUESTRA_INDICE_AUSENTISMO '" & Txtcod_Fabrica & "','" & Txt_Tipoplanilla & "','D','" & dtpFechaIni.Value & "','" & dtpFechaFin.Value & "','" & sCesados & "'"
    strSQLResCar = "EXEC RH_MUESTRA_INDICE_AUSENTISMO '" & Txtcod_Fabrica & "','" & Txt_Tipoplanilla & "','C','" & dtpFechaIni.Value & "','" & dtpFechaFin.Value & "','" & sCesados & "'"
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open App.Path & "\RptIndiceAusentismoPersonal.xlt"
      
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQLRes, strSQLDet, strSQLResCar, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipoplanilla) & "-" & Trim(Txt_Planilla), dtpFechaIni.Value, dtpFechaFin.Value, Dias
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


