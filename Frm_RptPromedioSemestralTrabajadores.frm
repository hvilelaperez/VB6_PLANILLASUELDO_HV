VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_RptPromedioSemestralTrabajadores 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Promedios Semestrales de Trabajadores"
   ClientHeight    =   2316
   ClientLeft      =   36
   ClientTop       =   336
   ClientWidth     =   6228
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   7.8
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   2316
   ScaleWidth      =   6228
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame famFrm 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2220
      Left            =   84
      TabIndex        =   0
      Top             =   0
      Width           =   6012
      Begin VB.TextBox Txt_Tipoplanilla 
         Height          =   285
         Left            =   1560
         TabIndex        =   11
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2280
         TabIndex        =   10
         Top             =   720
         Width           =   3612
      End
      Begin VB.ComboBox cbMesTope 
         Height          =   288
         ItemData        =   "Frm_RptPromedioSemestralTrabajadores.frx":0000
         Left            =   4680
         List            =   "Frm_RptPromedioSemestralTrabajadores.frx":0028
         TabIndex        =   4
         Top             =   1080
         Width           =   1212
      End
      Begin VB.TextBox txtAnoTope 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3100
         MaxLength       =   4
         TabIndex        =   3
         Top             =   1080
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2280
         TabIndex        =   2
         Top             =   360
         Width           =   3612
      End
      Begin VB.TextBox TxtCod_Fabrica 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   1
         Top             =   360
         Width           =   735
      End
      Begin VB.CommandButton cmdExportar 
         Caption         =   "&Exportar e Imprimir"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   7.8
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   372
         Left            =   3840
         TabIndex        =   5
         Top             =   1680
         Width           =   2052
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año Tope"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   192
         Left            =   2280
         TabIndex        =   9
         Top             =   1104
         Width           =   720
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Planilla"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   192
         Left            =   240
         TabIndex        =   8
         Top             =   760
         Width           =   1128
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   192
         Left            =   240
         TabIndex        =   7
         Top             =   408
         Width           =   552
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes Tope"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   192
         Left            =   3900
         TabIndex        =   6
         Top             =   1104
         Width           =   744
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   240
         X2              =   5880
         Y1              =   1560
         Y2              =   1560
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   677
      _cy             =   677
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RptPromedioSemestralTrabajadores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Private strSQL As String


Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaFabrica 1: Txt_Tipoplanilla.SetFocus
    End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaFabrica 2: Txt_Tipoplanilla.SetFocus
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

Private Sub txtAnoTope_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cbMesTope.ListIndex = 0: cbMesTope.SetFocus
    End If
End Sub

Private Sub cmdExportar_Click()
    Call Reporte
End Sub


'*****************************************************************************************
' Metodos Privados [de Usuario]
'*****************************************************************************************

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
            TxtCod_Fabrica = rstAux!cod_fabrica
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

Public Sub BUSCA_TIPTRABAJADOR(tipo As Integer)
    On Error GoTo hand
    Select Case tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Txt_Tipoplanilla.Text) & "' and Cod_Fabrica= '" & TxtCod_Fabrica.Text & "' "
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    txtAnoTope.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%'  and Cod_Fabrica= '" & TxtCod_Fabrica.Text & "'  ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where  Cod_Fabrica= '" & TxtCod_Fabrica.Text & "'  ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Txt_Tipoplanilla = Trim(Codigo)
                        Txt_Planilla = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                      txtAnoTope.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
    Exit Sub
hand:
    ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Sub Reporte()
    On Error GoTo ErrorImpresion
    Dim oRs As New Recordset
    Dim sRutaImg As String
    Dim sTipoPlanilla As String * 1
    Dim sAno As String * 4
    Dim sMes As String * 2
    
    sTipoPlanilla = Trim$(Me.Txt_Tipoplanilla.Text)
    sAno = Trim$(Me.txtAnoTope)
    sMes = Right("0" & Trim$(Me.cbMesTope.ListIndex + 1), 2)
        
    sRutaImg = DevuelveCampo("SELECT Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE cod_EMPRESA ='" & Right(Me.TxtCod_Fabrica, 2) & "'", cCONNECT)
    strSQL = " exec RH_MUESTRA_PROMEDIOS '" & Me.TxtCod_Fabrica & "', '" & sTipoPlanilla & "', '" & sAno & "', '" & sMes & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount > 0 Then
        Dim oo As Object

        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open App.Path & "\Rpt_PromedioSemestralDeTrabajadores.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "REPORTE", oRs, sRutaImg, Me.TxtNom_Fabrica, Trim$(Me.Txt_Planilla.Text), sAno, Trim$(Me.cbMesTope.Text)
        Set oo = Nothing
    End If
    Set oRs = Nothing
    
    Exit Sub
ErrorImpresion:
    Set oo = Nothing: Set oRs = Nothing
    ErrorHandler Err, "Reporte"
End Sub


