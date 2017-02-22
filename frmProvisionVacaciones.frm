VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmProvisionVacaciones 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Provision Vacaciones"
   ClientHeight    =   2310
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5940
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2310
   ScaleWidth      =   5940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkIncluirAsigFam 
      Caption         =   "Incluir Asignación Familiar"
      Height          =   225
      Left            =   3210
      TabIndex        =   10
      Top             =   1260
      Width           =   2445
   End
   Begin VB.CheckBox chkIncluirRemVariable 
      Caption         =   "Incluir Remuneración Variable"
      Height          =   225
      Left            =   210
      TabIndex        =   9
      Top             =   1260
      Width           =   2445
   End
   Begin MSComCtl2.DTPicker dtpFechaCalculo 
      Height          =   315
      Left            =   1320
      TabIndex        =   4
      Top             =   840
      Width           =   2235
      _ExtentX        =   3942
      _ExtentY        =   556
      _Version        =   393216
      Format          =   16449537
      CurrentDate     =   40199
   End
   Begin VB.TextBox Txt_Tipo 
      Height          =   285
      Left            =   1320
      TabIndex        =   2
      Top             =   435
      Width           =   735
   End
   Begin VB.TextBox Txt_Planilla 
      Height          =   285
      Left            =   2040
      TabIndex        =   3
      Top             =   435
      Width           =   3735
   End
   Begin VB.TextBox TxtNom_Fabrica 
      Height          =   285
      Left            =   2040
      TabIndex        =   1
      Top             =   75
      Width           =   3705
   End
   Begin VB.TextBox Txtcod_Fabrica 
      Height          =   285
      Left            =   1320
      MaxLength       =   3
      TabIndex        =   0
      Top             =   75
      Width           =   705
   End
   Begin FunctionsButtons.FunctButt fnbOperacion 
      Height          =   510
      Left            =   1740
      TabIndex        =   5
      Top             =   1710
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmProvisionVacaciones.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Fecha Calculo"
      Height          =   195
      Left            =   90
      TabIndex        =   8
      Top             =   900
      Width           =   1020
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Trabajador"
      Height          =   195
      Left            =   90
      TabIndex        =   7
      Top             =   480
      Width           =   1125
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Fabrica:"
      Height          =   195
      Left            =   90
      TabIndex        =   6
      Top             =   120
      Width           =   570
   End
   Begin VB.Line Line1 
      X1              =   30
      X2              =   5940
      Y1              =   1560
      Y2              =   1560
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3630
      Top             =   120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmProvisionVacaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String

Dim strSQL As String
Private Sub fnbOperacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Reporte
Case "CANCELAR"
    Unload Me
End Select
End Sub
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\rptProvisionVacaciones.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    Dim sRutaLogo As String

    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    Dim sIncluirRemVariable As String
    Dim sIncluirAsigFam As String
    sIncluirRemVariable = IIf(chkIncluirRemVariable.Value = 1, "S", "N")
    sIncluirAsigFam = IIf(chkIncluirAsigFam.Value = 1, "S", "N")
    
    Dim adoRs As ADODB.Recordset
    Set adoRs = CargarRecordSetDesconectado("RH_MUESTRA_PROVISION_VACACIONES '" & Txtcod_Fabrica.Text & "',  '" & Txt_Tipo.Text & "' ,'" & dtpFechaCalculo.Value & "','" & sIncluirRemVariable & "','" & sIncluirAsigFam & "'", cCONNECT)
    
    oo.Run "REPORTE", sRutaLogo, adoRs, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Txt_Tipo.Text & "-" & Txt_Planilla.Text, dtpFechaCalculo.Value
    'oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), SAno & Smes
    
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub


Private Sub Form_Load()
dtpFechaCalculo.Value = Date
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
End If

End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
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
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                 dtpFechaCalculo.SetFocus
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        dtpFechaCalculo.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            Txt_Tipo.SetFocus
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


