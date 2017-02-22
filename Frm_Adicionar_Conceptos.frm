VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Adicionar 
   Caption         =   "Adicionar"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5700
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   5700
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3135
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5655
      Begin VB.TextBox Txt_Desconcepto 
         Height          =   300
         Left            =   2040
         TabIndex        =   4
         Top             =   720
         Width           =   2175
      End
      Begin VB.TextBox Txt_Concepto 
         Height          =   300
         Left            =   1560
         TabIndex        =   3
         Top             =   720
         Width           =   495
      End
      Begin VB.TextBox Txt_Des_Tipo 
         Height          =   300
         Left            =   2040
         TabIndex        =   2
         Top             =   360
         Width           =   2175
      End
      Begin VB.TextBox Txt_Tipo_Concepto 
         Height          =   300
         Left            =   1560
         TabIndex        =   1
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox Txt_Importe 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   5
         Text            =   "0"
         Top             =   1080
         Width           =   975
      End
      Begin VB.TextBox Txt_Obs 
         Height          =   735
         Left            =   1560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   1560
         Width           =   3975
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   1440
         TabIndex        =   7
         Top             =   2520
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_Adicionar_Conceptos.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Observaciones"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1440
         Width           =   1065
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Importe"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   1080
         Width           =   525
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   720
         Width           =   690
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   1050
      End
   End
End
Attribute VB_Name = "Frm_Adicionar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CODIGO, dESCRIPCION, snum_corre As String
Public stipo_trabajador, scod_trabajador As String
Public sTip_Concepto, sCod_Concepto As String
Dim strSQL As String
Public Stipo, Saccion As String
Public Sub BUSCA_TIPOCONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipos_Concepto_Planilla WHERE Tip_Concepto = '" & Trim(Me.Txt_Tipo_Concepto.Text) & "'"
                    Me.Txt_Des_Tipo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Tipos_Concepto_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Des_Tipo.Text) & "%' ORDER BY Tip_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Tip_Concepto as 'Código', Descripción AS 'Descripción' FROM Rh_Tipos_Concepto_Planilla ORDER BY Tip_Concepto"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If CODIGO <> "" Then
                        Me.Txt_Tipo_Concepto = Trim(CODIGO)
                        Me.Txt_Des_Tipo = Trim(dESCRIPCION)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    Txt_Concepto.SetFocus
    End Select
    CODIGO = ""
    dESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub
Public Sub BUSCA_CONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' and Cod_Concepto='" & Txt_Concepto & "'"
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND  Descripción LIKE '%" & Trim(Me.Txt_Desconcepto.Text) & "%' ORDER BY Cod_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stipo & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' "
                        
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If CODIGO <> "" Then
                        Me.Txt_Concepto = Trim(CODIGO)
                        Me.Txt_Desconcepto = Trim(dESCRIPCION)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    Txt_Importe.SetFocus
    End Select
    CODIGO = ""
    dESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
        Grabar
Case "CANCELAR"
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

Private Sub Txt_Importe_GotFocus()
SelectionText Txt_Importe
End Sub

Private Sub Txt_Importe_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
Else
    Call SoloNumeros(Txt_Importe, KeyAscii, True, 2)
End If

End Sub


Private Sub Txt_Obs_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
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


Sub Grabar()
Dim sql As String
On Error GoTo hand


 sql = "Rh_Ingresa_Conceptos_Explo '" & Saccion & "','" & Stipo & "','" & snum_corre & "','002','" & _
 stipo_trabajador & "','" & scod_trabajador & "','" & sTip_Concepto & "','" & sCod_Concepto & _
 "','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & Txt_Importe & "','" & Txt_Obs & "'"

 Call ExecuteSQL(cCONNECT, sql)
 
 Unload Me
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Conceptos"
End Sub


