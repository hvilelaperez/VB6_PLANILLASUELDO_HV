VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Ingreso_ConceptosFijos_Libre 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Conceptos"
   ClientHeight    =   3570
   ClientLeft      =   -15
   ClientTop       =   270
   ClientWidth     =   5145
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3570
   ScaleWidth      =   5145
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Conceptos Afectos"
      Height          =   1035
      Left            =   420
      TabIndex        =   11
      Top             =   1770
      Width           =   4095
      Begin VB.CheckBox chkDescanso 
         Caption         =   "DESCANSO MEDICO"
         Height          =   195
         Left            =   2070
         TabIndex        =   15
         Top             =   690
         Width           =   1905
      End
      Begin VB.CheckBox chkCts 
         Caption         =   "CTS"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   360
         Width           =   975
      End
      Begin VB.CheckBox chkGratificacion 
         Caption         =   "GRATIFICACION"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   690
         Width           =   1575
      End
      Begin VB.CheckBox chkVacaciones 
         Caption         =   "VACACIONES"
         Height          =   195
         Left            =   2070
         TabIndex        =   12
         Top             =   360
         Width           =   1425
      End
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   300
      Left            =   1800
      TabIndex        =   6
      Top             =   1320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   529
      _Version        =   393216
      Format          =   107544577
      CurrentDate     =   38780
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1260
      TabIndex        =   7
      Top             =   2940
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Ingreso_ConceptosFijos_Libre.frx":0000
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
      MaxLength       =   1
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
   Begin VB.TextBox Txt_Des_Tipo 
      Height          =   300
      Left            =   2280
      TabIndex        =   1
      Top             =   240
      Width           =   2235
   End
   Begin VB.TextBox Txt_Concepto 
      Height          =   300
      Left            =   1800
      MaxLength       =   2
      TabIndex        =   2
      Top             =   600
      Width           =   495
   End
   Begin VB.TextBox Txt_Desconcepto 
      Height          =   300
      Left            =   2280
      TabIndex        =   3
      Top             =   600
      Width           =   2235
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
Attribute VB_Name = "Frm_Ingreso_ConceptosFijos_Libre"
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
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla_Libre WHERE Tip_Planilla = '" & STIPO & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' and Cod_Concepto='" & Txt_Concepto & "' And Flg_Fijo='S' "
                    Me.Txt_Desconcepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Codigos_Concepto_Planilla_Libre WHERE Tip_Planilla = '" & STIPO & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' AND  Descripción LIKE '%" & Trim(Me.Txt_Desconcepto.Text) & "% And Flg_Fijo='S' ORDER BY Cod_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla_Libre WHERE Tip_Planilla = '" & STIPO & "' AND Tip_Concepto= '" & Txt_Tipo_Concepto & "' And Flg_Fijo='S' "
                        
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
Dim sVacaciones As String
Dim sDesMedico As String
Dim sCts As String
Dim sGratificacion As String

On Error GoTo hand

If chkVacaciones.Value = 1 Then sVacaciones = "S" Else sVacaciones = "N"
If chkDescanso.Value = 1 Then sDesMedico = "S" Else sDesMedico = "N"
If chkCts.Value = 1 Then sCts = "S" Else sCts = "N"
If chkGratificacion.Value = 1 Then sGratificacion = "S" Else sGratificacion = "N"

strSQL = "EXEC RH_UP_CONCEPTOS_FIJOS_LIBRE '" & Saccion & "','" & Scod_Fabrica & "','" & stip_Trabajador & "','" & scod_trabajador & _
"','" & Txt_Tipo_Concepto & "','" & Txt_Concepto & "','" & DTPicker1 & "','" & Txt_Importe & "','" & vusu & "','" & ComputerName & _
"','" & sVacaciones & "','" & sDesMedico & "','" & sCts & "','" & sGratificacion & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler err, "Dias Compensados"
End Sub


