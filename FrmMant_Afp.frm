VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form FrmManteConceptos 
   Caption         =   "Mantenimiento Conceptos"
   ClientHeight    =   6960
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6945
   LinkTopic       =   "Form1"
   ScaleHeight     =   6960
   ScaleWidth      =   6945
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Txt_Concepto 
      Height          =   285
      Left            =   1800
      MaxLength       =   3
      TabIndex        =   5
      Top             =   4680
      Width           =   945
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   6975
      Begin VB.TextBox Txt_Tipoplanilla 
         Height          =   285
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   2295
      End
      Begin VB.CommandButton Cmd_Buscar 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   5400
         TabIndex        =   8
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox Txt_Destipo 
         Height          =   285
         Left            =   2040
         TabIndex        =   4
         Top             =   600
         Width           =   2295
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   240
         TabIndex        =   21
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   600
         Width           =   1050
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   1440
      TabIndex        =   10
      Top             =   6360
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmManteConceptos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1920
      Left            =   0
      TabIndex        =   11
      Top             =   4440
      Width           =   6945
      Begin VB.CheckBox chk_debe 
         Caption         =   "Tipo Cuenta"
         Height          =   255
         Left            =   3360
         TabIndex        =   20
         Top             =   960
         Width           =   1335
      End
      Begin VB.CheckBox chk_abre 
         Caption         =   "Abre Concepto"
         Height          =   255
         Left            =   1800
         TabIndex        =   19
         Top             =   1320
         Width           =   1455
      End
      Begin VB.CheckBox chk_prima 
         Caption         =   "Incluye Prima Textil"
         Height          =   255
         Left            =   3360
         TabIndex        =   18
         Top             =   1320
         Width           =   1815
      End
      Begin VB.CheckBox Chk_Calculado 
         Caption         =   "Calculado"
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   1320
         Width           =   1695
      End
      Begin VB.TextBox Txt_cta 
         Height          =   285
         Left            =   1800
         TabIndex        =   7
         Top             =   960
         Width           =   975
      End
      Begin VB.TextBox txtDes_concepto 
         Height          =   285
         Left            =   1800
         TabIndex        =   6
         Top             =   600
         Width           =   2895
      End
      Begin VB.Label Lbl_Cuenta 
         Height          =   255
         Left            =   4800
         TabIndex        =   22
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Contable"
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   960
         Width           =   1185
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   650
         Width           =   840
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   690
      End
   End
   Begin VB.Frame fraLista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3525
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   6960
      Begin GridEX20.GridEX gexLista 
         Height          =   3135
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   6750
         _ExtentX        =   11906
         _ExtentY        =   5530
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "FrmManteConceptos.frx":01A6
         FormatStyle(2)  =   "FrmManteConceptos.frx":02DE
         FormatStyle(3)  =   "FrmManteConceptos.frx":038E
         FormatStyle(4)  =   "FrmManteConceptos.frx":0442
         FormatStyle(5)  =   "FrmManteConceptos.frx":051A
         FormatStyle(6)  =   "FrmManteConceptos.frx":05D2
         FormatStyle(7)  =   "FrmManteConceptos.frx":06B2
         ImageCount      =   0
         PrinterProperties=   "FrmManteConceptos.frx":06D2
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   4800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmManteConceptos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim Stipo As String

Public codigo As String, Descripcion As String

Public Sub HABILITA_DATOS()
    If Stipo <> "U" Then
        Txt_Concepto.Enabled = True
        Me.txtDes_concepto.Enabled = True
        Me.Txt_cta.Enabled = True
        chk_abre.Enabled = True
        Chk_Calculado.Enabled = True
        chk_prima.Enabled = True
        chk_debe.Enabled = True
    End If
        'Txt_Concepto.Enabled = True
        Me.txtDes_concepto.Enabled = True
        Me.Txt_cta.Enabled = True
        chk_abre.Enabled = True
        Chk_Calculado.Enabled = True
        chk_prima.Enabled = True
        chk_debe.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Txt_Concepto.Enabled = False
    txtDes_concepto.Enabled = False
    Txt_cta.Enabled = False
    chk_abre.Enabled = False
    Chk_Calculado.Enabled = False
    chk_prima.Enabled = False
    chk_debe.Enabled = False

    'Txt_Peso.Enabled = False
End Sub

Sub CARGA_GRID()

    Strsql = "EXEC Hi_UP_MAN_CONCEPTOS 'V','" & Txt_Tipoplanilla & "','" & Txt_Tipo & "','','','','','',''"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    SetGeneralGridEX gexLista, 0, 1
    
     Call Configurar_Grid
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
    Else
        gexLista.Enabled = False
    End If
End Sub

Public Sub CARGA_DATOS()
    If Me.gexLista.RowCount > 0 Then
    Me.Txt_Concepto.Text = gexLista.Value(gexLista.Columns("Cod_Concepto").Index)
    Me.txtDes_concepto = gexLista.Value(gexLista.Columns("Descripcion").Index)
    Me.Txt_cta = RTrim(gexLista.Value(gexLista.Columns("Cod_CtaCont").Index))
        'Me.Txt_Peso.Text = gexLista.Value(gexLista.Columns("Peso").Index)
    If gexLista.Value(gexLista.Columns("Flg_Calculado").Index) = "S" Then
        Chk_Calculado.Value = Checked
    Else
        Chk_Calculado.Value = Unchecked
    End If
    If gexLista.Value(gexLista.Columns("Flg_Abre_por_Centro_Costo").Index) = "S" Then
        chk_abre.Value = Checked
        
    Else
        chk_abre.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("DH").Index) = "DEBE" Then
        chk_debe.Value = Checked
        Lbl_Cuenta = "DEBE"
    Else
        chk_debe.Value = Unchecked
        Lbl_Cuenta = "HABER"
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Incluido_Prima").Index) = "S" Then
        chk_prima.Value = Checked
    Else
        chk_prima.Value = Unchecked
    End If

        
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
    Me.Txt_Concepto = ""
    Me.Txt_cta = ""
    Me.txtDes_concepto = ""
    
    
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    If Me.txtDes_concepto = "" Then
    End If
End Function

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
        Con.BeginTrans
        
        Strsql = "EXEC Hi_UP_MAN_CONCEPTOS '" & _
        Stipo & "','" & Txt_Tipoplanilla & "','" & Txt_Tipo & _
        "','" & Txt_Concepto & "','" & txtDes_concepto & "','" & IIf(Chk_Calculado, "S", "N") & _
        "','" & Txt_cta & "','" & IIf(chk_abre, "S", "N") & "','" & IIf(chk_debe, "S", "N") & "','" & IIf(chk_prima, "S", "N") & "'"
        
        Con.Execute Strsql
        
        Con.CommitTrans
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub

Sub ELIMINAR_DATOS()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
       
       Strsql = "EXEC Hi_UP_MAN_CONCEPTOS '" & _
        Stipo & "','" & Txt_Tipoplanilla & "','" & Txt_Tipo & _
        "','" & Txt_Concepto & "','" & txtDes_concepto & "','" & IIf(Chk_Calculado, "S", "N") & _
        "','" & Txt_cta & "','" & IIf(chk_abre, "S", "N") & "','" & IIf(chk_debe, "1", "2") & "','" & IIf(chk_prima, "S", "N") & "'"
        
      Con.Execute Strsql
    Con.CommitTrans
    

    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Eliminar_Datos"

End Sub

Private Sub Command1_Click()

End Sub

Private Sub chk_debe_Click()
If chk_debe.Value = Checked Then
    Lbl_Cuenta = "DEBE"
Else
    Lbl_Cuenta = "HABER"
End If
End Sub

Private Sub Cmd_Buscar_Click()
CARGA_GRID
Call INHABILITA_DATOS
End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            Stipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Txt_Concepto.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            Stipo = "U"
            Call HABILITA_DATOS
            Me.txtDes_concepto.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If ELIMINAR = vbYes Then
                Stipo = "D"
                If VALIDA_DATOS Then
                    Call ELIMINAR_DATOS
                    Call CARGA_GRID
                    Stipo = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                Stipo = ""
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            Stipo = ""
         Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub Configurar_Grid()
    'Me.gexLista.Columns("Cod_Canilla").Caption = "Codigo"
    'Me.gexLista.Columns("Cod_Canilla").Width = 1000
    'Me.gexLista.Columns("Cod_Maquina").Width = 1000
    'Me.gexLista.Columns("Cod_Maquina").Caption = "Maquina"
    
    'Me.gexLista.Columns("Descripcion").Width = 2500
   
    
    Me.gexLista.Columns("Tip_Concepto").Caption = "Tipo"
    Me.gexLista.Columns("Tip_Concepto").Width = "500"
    
    Me.gexLista.Columns("Cod_Concepto").Caption = "Concepto"
    Me.gexLista.Columns("Cod_Concepto").Width = "800"
    
    Me.gexLista.Columns("Descripcion").Caption = "Descripcion"
    Me.gexLista.Columns("Descripcion").Width = "2300"
    
    Me.gexLista.Columns("Flg_Calculado").Caption = "Calculado"
    Me.gexLista.Columns("Flg_Calculado").Width = "800"
    
    Me.gexLista.Columns("Cod_CtaCont").Caption = "Cuenta"
    Me.gexLista.Columns("Cod_CtaCont").Width = "900"
    
    Me.gexLista.Columns("Flg_Abre_por_Centro_Costo").Caption = "Abre"
    Me.gexLista.Columns("Flg_Abre_por_Centro_Costo").Width = "500"
    
    Me.gexLista.Columns("DH").Caption = "Tipo"
    Me.gexLista.Columns("DH").Width = "800"
     
        
    Me.gexLista.Columns("Flg_Incluido_Prima").Caption = "Inclu Prima"
    Me.gexLista.Columns("Flg_Incluido_Prima").Width = "800"
    
    
End Sub

Private Sub txtCod_Calidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Text1_Change()

End Sub

Private Sub Txt_canilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub Txt_Cmaquina_KeyPress(KeyAscii As Integer)


End Sub

Private Sub txtDes_Calidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub



Private Sub Txt_Peso_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub Txt_cta_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
Dim SQL As String
        KeyAscii = 0
        SQL = "select Descripcion from Rh_Tipos_Concepto_Planilla where Tip_Concepto='" & Txt_Tipo & "'"
        Txt_Destipo = Trim(DevuelveCampo(SQL, cCONNECT))
        Cmd_Buscar.SetFocus
                
        If Txt_Destipo = "" Then
            MsgBox "Tipo No Existe ........"
            Txt_Tipo.SetFocus
            Exit Sub
        End If
          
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

Private Sub txtDes_canilla_KeyPress(KeyAscii As Integer)
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Txt_Tipoplanilla.Text) & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
                    Txt_Tipo.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla ORDER BY Descripción"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipoplanilla = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                      Txt_Tipo.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub


Private Sub txtDes_concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub
