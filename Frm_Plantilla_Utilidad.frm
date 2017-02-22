VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Plantilla_Utilidad 
   Caption         =   "Pase Planilla"
   ClientHeight    =   1875
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6675
   LinkTopic       =   "Form1"
   ScaleHeight     =   1875
   ScaleWidth      =   6675
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtdesnum 
      Height          =   300
      Left            =   2865
      TabIndex        =   3
      Top             =   660
      Width           =   3540
   End
   Begin VB.Frame Frame1 
      Height          =   1830
      Left            =   0
      TabIndex        =   2
      Top             =   -60
      Width           =   6600
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1830
         TabIndex        =   0
         Top             =   405
         Width           =   1005
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2865
         TabIndex        =   1
         Top             =   405
         Width           =   1740
      End
      Begin VB.TextBox txtnumero 
         Height          =   300
         Left            =   1815
         TabIndex        =   5
         Top             =   720
         Width           =   1035
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   1815
         TabIndex        =   4
         Top             =   1200
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_Plantilla_Utilidad.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Número de Planilla : "
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   765
         Width           =   1455
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Trabajador: "
         Height          =   195
         Left            =   255
         TabIndex        =   6
         Top             =   435
         Width           =   1530
      End
   End
End
Attribute VB_Name = "Frm_Plantilla_Utilidad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo, Descripcion, sNum_corre As String
Public sTipo_Trabajador, sCod_Trabajador, SANO As String
Public sTip_Concepto, sCod_Concepto As String
Public scod_Fabrica As String
Dim strSQL As String
Public sTipo, sAccion As String

'Califica si es pase a planilla temporal solo para el pago o es a la planilla normal
Public TipoPaseTemporal As Boolean

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            If Not TipoPaseTemporal Then
                SQL = "rh_transfiera_utilidades_planilla  '" & scod_Fabrica & "','" & Trim(Txt_Tipo.Text) & "','" & SANO & "','" & Trim(txtnumero.Text) & "','" & vusu & "','" & ComputerName & "'"
            Else
                SQL = "rh_transfiera_utilidades_planilla_temporal  '" & scod_Fabrica & "','" & Trim(Txt_Tipo.Text) & "','" & SANO & "','" & Trim(txtnumero.Text) & "','" & vusu & "','" & ComputerName & "'"
            End If
            Call ExecuteSQL(cCONNECT, SQL)
            Unload Me
            
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Sub Grabar()
Dim SQL As String
On Error GoTo Hand


 SQL = "RH_agregar_Utilidades  '" & sAccion & "','" & Trim(scod_Fabrica) & "','" & Trim(txtano.Text) & "','" & Trim(txtnumero.Text) & "','" & Trim(txtimporte.Text) & "'"

 Call ExecuteSQL(cCONNECT, SQL)
 
 Unload Me
Exit Sub
Hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Conceptos"
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo Hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and Cod_Fabrica='001'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla Where  Cod_Fabrica='001' ORDER BY Descripción"
                    
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                 '   dtpAnoMes.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
Hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
            If Txt_Tipo <> "" Then
                txtnumero.SetFocus
            End If
        End If
        If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
            Fra_Anomes.Visible = False
            fraSemana.Visible = True
            txtAnhioSem.SetFocus
              If Txt_Tipo <> "" Then
                txtnumero.SetFocus
            End If
        Else
            'Fra_Anomes.Visible = True
            'fraSemana.Visible = False
            'dtpAnoMes.SetFocus
        
        End If
        
        
    End If
      If Txt_Tipo <> "" Then
                txtnumero.SetFocus
            End If
End Sub


Private Sub txtnumero_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Frm_Planilla_Utilidades.scod_Fabrica = Trim(scod_Fabrica)
    Frm_Planilla_Utilidades.stip_emp = Trim(Txt_Tipo.Text)
    If TipoPaseTemporal Then Frm_Planilla_Utilidades.TipoPaseTemporal = True
    
    Frm_Planilla_Utilidades.Mostrar
    Frm_Planilla_Utilidades.Show 1
    Set Frm_Planilla_Utilidades = Nothing

  End If
End Sub
