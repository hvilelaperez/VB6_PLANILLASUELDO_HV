VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Ingreso_ConceptosFijos 
   Caption         =   "Conceptos"
   ClientHeight    =   2520
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5280
   LinkTopic       =   "Form1"
   ScaleHeight     =   2520
   ScaleWidth      =   5280
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   300
      Left            =   1800
      TabIndex        =   6
      Top             =   1320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   529
      _Version        =   393216
      Format          =   107216897
      CurrentDate     =   38780
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1320
      TabIndex        =   7
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Ingreso_ConceptosFijos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox Txt_Importe 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1800
      TabIndex        =   5
      Text            =   "0"
      Top             =   960
      Width           =   975
   End
   Begin VB.TextBox Txt_Tipo_Concepto 
      Height          =   300
      Left            =   1800
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
   Begin VB.TextBox Txt_Des_Tipo 
      Height          =   300
      Left            =   2280
      TabIndex        =   1
      Top             =   240
      Width           =   2175
   End
   Begin VB.TextBox Txt_Concepto 
      Height          =   300
      Left            =   1800
      TabIndex        =   2
      Top             =   600
      Width           =   495
   End
   Begin VB.TextBox Txt_Desconcepto 
      Height          =   300
      Left            =   2280
      TabIndex        =   3
      Top             =   600
      Width           =   2175
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Fecha Vigencia"
      Height          =   195
      Left            =   480
      TabIndex        =   10
      Top             =   1320
      Width           =   1110
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Concepto"
      Height          =   195
      Left            =   480
      TabIndex        =   9
      Top             =   240
      Width           =   1050
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Concepto"
      Height          =   195
      Left            =   480
      TabIndex        =   8
      Top             =   600
      Width           =   690
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Importe"
      Height          =   195
      Left            =   480
      TabIndex        =   4
      Top             =   960
      Width           =   525
   End
End
Attribute VB_Name = "Frm_Ingreso_ConceptosFijos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo As String
Public Descripcion As String
Public STIPO As String
Public Saccion As String
Dim strSQL As String
Public Scod_Fabrica As String
Public stip_Trabajador As String
Public scod_trabajador As String



Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    FunctButt1.SetFocus
End If
End Sub

Private Sub Form_Load()
DTPicker1.Value = Date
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
        If Txt_Concepto.Text <> "" Then Txt_Importe.SetFocus
        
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
    If DTPicker1.Enabled = True Then
        DTPicker1.SetFocus
    Else
         SendKeys "{TAB}"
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
        Txt_Concepto.SetFocus
    End If
End Sub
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
                    If codigo <> "" Then
                        Me.Txt_Tipo_Concepto = Trim(codigo)
                        Me.Txt_Des_Tipo = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    Txt_Concepto.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub
Public Sub BUSCA_CONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & STIPO & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' and Cod_Concepto='" & Txt_Concepto & "' And Flg_Fijo='S' "
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & STIPO & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND  Descripción LIKE '%" & Trim(Me.Txt_Desconcepto.Text) & "% And Flg_Fijo='S' ORDER BY Cod_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & STIPO & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' And Flg_Fijo='S' "
                        
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Concepto = Trim(codigo)
                        Me.Txt_Desconcepto = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    Txt_Importe.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
        
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO CONCEPTO"
End Sub



Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC RH_UP_CONCEPTOS_FIJOS '" & Saccion & "','" & Scod_Fabrica & "','" & stip_Trabajador & "','" & scod_trabajador & _
"','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & DTPicker1 & "','" & Txt_Importe & "','" & vusu & "','" & ComputerName & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler err, "Dias Compensados"
End Sub


