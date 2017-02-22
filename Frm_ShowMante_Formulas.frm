VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form Frm_ShowMante_Formulas 
   Caption         =   "Detalle Formulas"
   ClientHeight    =   6075
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6855
   LinkTopic       =   "Form1"
   ScaleHeight     =   6075
   ScaleWidth      =   6855
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      Height          =   615
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   6855
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1755
         TabIndex        =   2
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1035
         MaxLength       =   3
         TabIndex        =   1
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   360
         TabIndex        =   15
         Top             =   240
         Width           =   570
      End
   End
   Begin VB.Frame Frame2 
      Height          =   3255
      Left            =   0
      TabIndex        =   12
      Top             =   600
      Width           =   6855
      Begin GridEX20.GridEX GridEX1 
         Height          =   3015
         Left            =   45
         TabIndex        =   13
         Top             =   120
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   5318
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_ShowMante_Formulas.frx":0000
         Column(2)       =   "Frm_ShowMante_Formulas.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowMante_Formulas.frx":016C
         FormatStyle(2)  =   "Frm_ShowMante_Formulas.frx":02A4
         FormatStyle(3)  =   "Frm_ShowMante_Formulas.frx":0354
         FormatStyle(4)  =   "Frm_ShowMante_Formulas.frx":0408
         FormatStyle(5)  =   "Frm_ShowMante_Formulas.frx":04E0
         FormatStyle(6)  =   "Frm_ShowMante_Formulas.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowMante_Formulas.frx":0678
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   0
      TabIndex        =   0
      Top             =   3840
      Width           =   6855
      Begin VB.TextBox txtDes_concepto 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2280
         TabIndex        =   6
         Top             =   600
         Width           =   2295
      End
      Begin VB.TextBox Txt_Factor 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   7
         Text            =   "1"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox Txt_Tipo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox Txt_Destipo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2280
         TabIndex        =   4
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox Txt_Concepto 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   5
         Top             =   600
         Width           =   705
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   600
         Width           =   690
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Factor"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   960
         Width           =   450
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Concepto"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   1050
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   1680
      TabIndex        =   8
      Top             =   5520
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"Frm_ShowMante_Formulas.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
End
Attribute VB_Name = "Frm_ShowMante_Formulas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Stip_Planilla As String
Public Stip_Concepto As String
Public sCod_Concepto As String
Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Dim sql As String
Dim SSEC As Integer
Dim STIPO As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
Case "MODIFICAR"
Case "ELIMINAR"
Case "SALIR"
    Unload Me
End Select
End Sub


Public Sub CARGA_GRID()

strSQL = "RH_Sm_Muestra_Detalle_Formula  '" & Stip_Planilla & "','" & Stip_Concepto & "','" & sCod_Concepto & "','" & Txtcod_Fabrica & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

SetGeneralGridEX GridEX1, 0, 1

GridEX1.Columns("Tip_Planilla_Aso").Width = 0

GridEX1.Columns("Sec").Width = 500
GridEX1.Columns("Concepto").Width = 1000
GridEX1.Columns("Descripcion").Width = 2500


    
End Sub



Private Sub ELIMINAR()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar Datos Familiares"
    
    If MsgBox("Desea Eliminar Datos Familiares", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
     sql = "Rh_Actualiza_Datos_Familiares 'D','" & scod_fabrica & "','" & stip_trabajador & "','" & sCod_trabajador & _
    "','" & GridEX1.Value(GridEX1.Columns("cod_Tipo").Index) & "','" & GridEX1.Value(GridEX1.Columns("Sec").Index) & "','','','','','','" & vusu & "','" & ComputerName & "'"


    ExecuteSQL cCONNECT, sql
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub






Private Sub Form_Load()
CARGA_GRID
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
 Call Me.CARGA_DATOS
End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.Txt_Concepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
            
        Else
            Call Me.BUSCA_CONCEPTO(1)
        End If
        Txt_Factor.SetFocus
    End If

End Sub

Private Sub Txt_Factor_GotFocus()
SelectionText Txt_Factor
End Sub

Private Sub Txt_Factor_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    MantFunc1.SetFocus
End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
Dim sql As String
        KeyAscii = 0
        sql = "select Descripcion from Rh_Tipos_Concepto_Planilla where Tip_Concepto='" & Txt_Tipo & "'"
        Txt_Destipo = Trim(DevuelveCampo(sql, cCONNECT))
        Txt_Concepto.SetFocus
                
        If Txt_Destipo = "" Then
            MsgBox "Tipo No Existe ........"
            Txt_Tipo.SetFocus
            Exit Sub
        End If
          
    End If

End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        CARGA_GRID
    End If
End If

End Sub

Private Sub txtDes_concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.txtDes_concepto.Text) = "" Then
            Call Me.BUSCA_CONCEPTO(3)
        Else
            Call Me.BUSCA_CONCEPTO(2)
        End If
    End If

End Sub


Public Sub BUSCA_CONCEPTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stip_Planilla & "' AND Tip_Concepto= '" & Txt_Tipo & "' and Cod_Concepto='" & Txt_Concepto & "' "
                    Me.txtDes_concepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código', Descripción as 'Descripción' FROM Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stip_Planilla & "' AND Tip_Concepto= '" & Txt_Tipo & "' AND  Descripción LIKE '%" & Trim(Me.txtDes_concepto.Text) & "%  ORDER BY Cod_Concepto"
                    Else
                        oTipo.sQuery = "SELECT Cod_Concepto as 'Código',Descripcion as 'Descripción' FROM  Rh_Codigos_Concepto_Planilla WHERE Tip_Planilla = '" & Stip_Planilla & "' AND Tip_Concepto= '" & Txt_Tipo & "'"
                        
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Concepto = Trim(Codigo)
                        Me.txtDes_concepto = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    Txt_Factor.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO CONCEPTO"
End Sub
Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            STIPO = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Txt_Tipo.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            STIPO = "U"
            Call HABILITA_DATOS
            Me.txtDes_concepto.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If ELIMINAR = vbYes Then
                STIPO = "D"
                If VALIDA_DATOS Then
                    Call ELIMINAR_DATOS
                    Call CARGA_GRID
                    STIPO = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                STIPO = ""
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            STIPO = ""
         Case "SALIR"
            Unload Me
    End Select
End Sub


Public Sub LIMPIA_DATOS()
    Txt_Tipo.Text = ""
    Me.Txt_Concepto = ""
    txtDes_concepto = ""
    Me.Txt_Destipo = ""
    Me.Txt_Factor = "1"
    
    
End Sub

Public Sub HABILITA_DATOS()
    If STIPO <> "U" Then
        Txt_Tipo.Enabled = True
        Me.Txt_Concepto.Enabled = True
        Me.txtDes_concepto.Enabled = True
        Txt_Destipo.Enabled = True
        Txt_Factor.Enabled = True
        
    End If
        Txt_Tipo.Enabled = True
        Me.Txt_Concepto.Enabled = True
        Me.txtDes_concepto.Enabled = True
        Txt_Destipo.Enabled = True
        Txt_Factor.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Txt_Tipo.Enabled = False
    Txt_Concepto.Enabled = False
    txtDes_concepto.Enabled = False
    Txt_Destipo.Enabled = False
    Txt_Factor.Enabled = False
    
End Sub

Public Sub CARGA_DATOS()
    If Me.GridEX1.RowCount > 0 Then
        Me.Txt_Tipo = Left(GridEX1.Value(GridEX1.Columns("Concepto").Index), 1)
        sql = "select Descripcion from Rh_Tipos_Concepto_Planilla where Tip_Concepto='" & Txt_Tipo & "'"
        Txt_Destipo = Trim(DevuelveCampo(sql, cCONNECT))
        SSEC = GridEX1.Value(GridEX1.Columns("sEC").Index)
        
        
        Me.Txt_Concepto.Text = Right(GridEX1.Value(GridEX1.Columns("Concepto").Index), 2)
        Me.txtDes_concepto = GridEX1.Value(GridEX1.Columns("Descripcion").Index)
        Me.Txt_Factor = GridEX1.Value(GridEX1.Columns("Factor").Index)
    
    Else
        Call LIMPIA_DATOS
    End If
End Sub




Sub ELIMINAR_DATOS()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
    
        strSQL = "EXEC Hi_UP_MAN_FORMULA_cONCEPTOS '" & _
        STIPO & "','" & Stip_Planilla & "','" & Stip_Concepto & _
        "','" & sCod_Concepto & "','" & SSEC & "','" & Stip_Planilla & "','" & Txt_Tipo & "','" & Txt_Concepto & "','" & CDbl(Txt_Factor) & "','" & Txtcod_Fabrica & "','" & vusu & "'"
 
      Con.Execute strSQL
    Con.CommitTrans
    

    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Eliminar_Datos"

End Sub





Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
        Con.BeginTrans
        
        strSQL = "EXEC Hi_UP_MAN_FORMULA_cONCEPTOS '" & _
        STIPO & "','" & Stip_Planilla & "','" & Stip_Concepto & _
        "','" & sCod_Concepto & "','" & SSEC & "','" & Stip_Planilla & "','" & Txt_Tipo & "','" & Txt_Concepto & "','" & CDbl(Txt_Factor) & "','" & Txtcod_Fabrica & "','" & vusu & "'"
        
        Con.Execute strSQL
        
        Con.CommitTrans
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub
Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
End Function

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
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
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




