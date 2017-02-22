VERSION 5.00
Begin VB.Form frmDescansosMedicos 
   Caption         =   "Descansos Médicos"
   ClientHeight    =   3255
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5190
   LinkTopic       =   "Form1"
   ScaleHeight     =   3255
   ScaleWidth      =   5190
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4695
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1800
         MaxLength       =   3
         TabIndex        =   1
         Top             =   480
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2520
         TabIndex        =   2
         Top             =   480
         Width           =   1545
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2520
         TabIndex        =   4
         Top             =   840
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1800
         TabIndex        =   3
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1800
         TabIndex        =   5
         Top             =   1200
         Width           =   1095
      End
      Begin VB.TextBox txtPeriodo 
         Height          =   285
         Left            =   1800
         TabIndex        =   6
         Top             =   1560
         Width           =   495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   480
         TabIndex        =   12
         Top             =   480
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   480
         TabIndex        =   11
         Top             =   840
         Width           =   1125
      End
      Begin VB.Label Label2 
         Caption         =   "Año :"
         Height          =   255
         Left            =   480
         TabIndex        =   10
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label4 
         Caption         =   "Periodo"
         Height          =   255
         Left            =   480
         TabIndex        =   9
         Top             =   1560
         Width           =   1095
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   2760
      TabIndex        =   8
      Top             =   2520
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprimir"
      Height          =   495
      Left            =   840
      TabIndex        =   7
      Top             =   2520
      Width           =   1695
   End
End
Attribute VB_Name = "frmDescansosMedicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public descripcion As String
Public strSQL As String
Public tipo As String


    
Private Sub Command1_Click()
Call Reporte
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        'If Txt_Tipo <> "" And Option2 Then TxtTip_Trabajador.SetFocus
        
    End If

End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   txtPeriodo.SetFocus
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
         Txt_Tipo.SetFocus
    End If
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
            Txtcod_Fabrica = rstAux!cod_fabrica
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

Public Sub BUSCA_TIPTRABAJADOR(tipo As Integer)
On Error GoTo hand
    Select Case tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(descripcion)
                        txtAno.SetFocus
                    Else
                        Me.Txt_Tipo = ""
                        Me.Txt_Planilla = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    codigo = ""
    descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO TRABAJADOR"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    'strSQL = "Planeamiento_Analisis_Abastecimiento_Avios_Semanal '" & DTPInicio & "','" & DTPFin & "'"
    
    Set oo = CreateObject("excel.application")
    If tipo = "1" Then
        oo.Workbooks.Open vRuta & "\RptDescansosMedicos.XLT"
    ElseIf tipo = "2" Then
        oo.Workbooks.Open vRuta & "\RptSubsidios.XLT"
    End If
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Txtcod_Fabrica, Txt_Tipo, Trim(txtAno), Trim(txtPeriodo), TxtNom_Fabrica, Txt_Planilla, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Command1.SetFocus
End If
End Sub
