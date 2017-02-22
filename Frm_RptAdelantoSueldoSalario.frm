VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_RptAdelantoSueldoSalario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Reporte de Adelantos de Sueldo/Salario"
   ClientHeight    =   2184
   ClientLeft      =   36
   ClientTop       =   324
   ClientWidth     =   6204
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
   ScaleHeight     =   2184
   ScaleWidth      =   6204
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
      Height          =   2052
      Left            =   80
      TabIndex        =   0
      Top             =   0
      Width           =   6012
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
         Left            =   3720
         TabIndex        =   5
         Top             =   1560
         Width           =   2052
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
         Left            =   1320
         MaxLength       =   3
         TabIndex        =   1
         Top             =   360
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
         Left            =   2028
         TabIndex        =   2
         Top             =   360
         Width           =   3705
      End
      Begin MSComCtl2.DTPicker dtpFecFin 
         Height          =   288
         Left            =   4200
         TabIndex        =   4
         Top             =   840
         Width           =   1548
         _ExtentX        =   2731
         _ExtentY        =   508
         _Version        =   393216
         Format          =   23920641
         CurrentDate     =   39339
      End
      Begin MSComCtl2.DTPicker dtpFecIni 
         Height          =   312
         Left            =   1320
         TabIndex        =   3
         Top             =   840
         Width           =   1548
         _ExtentX        =   2731
         _ExtentY        =   550
         _Version        =   393216
         Format          =   23920641
         CurrentDate     =   39339
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   240
         X2              =   5760
         Y1              =   1440
         Y2              =   1440
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Inicio"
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
         Top             =   900
         Width           =   864
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Fin"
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
         Left            =   3360
         TabIndex        =   7
         Top             =   900
         Width           =   708
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica :"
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
         TabIndex        =   6
         Top             =   408
         Width           =   612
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
Attribute VB_Name = "Frm_RptAdelantoSueldoSalario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public codigo As String
Public descripcion As String
Private strSQL As String


Private Sub Form_Load()
    Me.dtpFecIni.Value = DateAdd("d", -1, Date): Me.dtpFecFin.Value = Date
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaFabrica 1: dtpFecIni.SetFocus
    End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaFabrica 2: dtpFecIni.SetFocus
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
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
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


Sub Reporte()
    On Error GoTo ErrorImpresion
    Dim oRs As New Recordset
    Dim sRutaImg As String
        
    sRutaImg = DevuelveCampo("SELECT Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE cod_EMPRESA ='" & Right(Me.TxtCod_Fabrica, 2) & "'", cCONNECT)
    strSQL = " EXEC FI_MUESTRA_ADELANTOS_SALARIO_SUELDO '" & Me.TxtCod_Fabrica & "', '" & Me.dtpFecIni.Value & "', '" & Me.dtpFecFin.Value & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount > 0 Then
        Dim oo As Object
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open App.Path & "\Rpt_AdelantoSueldosSalarios.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "REPORTE", oRs, sRutaImg
        Set oo = Nothing
    End If
    Set oRs = Nothing
    
    Exit Sub
ErrorImpresion:
    Set oo = Nothing: Set oRs = Nothing
    ErrorHandler Err, "Reporte"
End Sub
