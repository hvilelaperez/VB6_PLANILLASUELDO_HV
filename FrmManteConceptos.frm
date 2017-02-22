VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmManteConceptos 
   Caption         =   "Mantenimiento Conceptos"
   ClientHeight    =   7395
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10080
   LinkTopic       =   "Form1"
   ScaleHeight     =   7395
   ScaleWidth      =   10080
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   8760
      TabIndex        =   25
      Top             =   6840
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~FORMULAS~Verdadero~Verdadero~&Detalle Formulas~0~0~1~~0~Falso~Falso~&Detalle Formulas~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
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
      TabIndex        =   15
      Top             =   0
      Width           =   10095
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
         Left            =   7560
         TabIndex        =   11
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
         TabIndex        =   23
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   600
         Width           =   1050
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   2400
      TabIndex        =   10
      Top             =   6840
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
      Height          =   2400
      Left            =   0
      TabIndex        =   13
      Top             =   4440
      Width           =   10065
      Begin VB.CheckBox ChkResu_Subsidio 
         Caption         =   "Imp. Resu Subsidio"
         Height          =   252
         Left            =   6540
         TabIndex        =   32
         Top             =   2040
         Width           =   1935
      End
      Begin VB.CheckBox chk_Remunerativo 
         Caption         =   "Remunerativo"
         Height          =   252
         Left            =   4560
         TabIndex        =   31
         Top             =   2040
         Width           =   1815
      End
      Begin VB.CheckBox chk_CosteoMoOp 
         Caption         =   "Costeo Mano de Obra Operario"
         Height          =   252
         Left            =   1800
         TabIndex        =   30
         Top             =   2040
         Width           =   2532
      End
      Begin VB.TextBox txtDesConceptoRTPS 
         Height          =   285
         Left            =   2520
         TabIndex        =   9
         Top             =   1320
         Width           =   3108
      End
      Begin VB.TextBox txtCodConceptoRTPS 
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   8
         Top             =   1320
         Width           =   708
      End
      Begin VB.CheckBox Chk_Tareo 
         Caption         =   "Tareo"
         Height          =   255
         Left            =   8220
         TabIndex        =   28
         Top             =   1680
         Width           =   1215
      End
      Begin VB.CheckBox chk_Hora 
         Caption         =   "Afecto Hora"
         Height          =   255
         Left            =   240
         TabIndex        =   27
         Top             =   2040
         Width           =   1215
      End
      Begin VB.CheckBox chk_Fijo 
         Caption         =   "Concepto Fijo"
         Height          =   255
         Left            =   6540
         TabIndex        =   26
         Top             =   1680
         Width           =   1455
      End
      Begin VB.CheckBox chk_debe 
         Caption         =   "Tipo Cuenta"
         Height          =   255
         Left            =   3360
         TabIndex        =   22
         Top             =   960
         Width           =   1335
      End
      Begin VB.CheckBox chk_abre 
         Caption         =   "Detallado por CCosto"
         Height          =   255
         Left            =   1800
         TabIndex        =   21
         Top             =   1680
         Width           =   1815
      End
      Begin VB.CheckBox chk_prima 
         Caption         =   "Incluye Prima Textil"
         Height          =   255
         Left            =   4560
         TabIndex        =   20
         Top             =   1680
         Width           =   1815
      End
      Begin VB.CheckBox Chk_Calculado 
         Caption         =   "Calculado"
         Height          =   255
         Left            =   240
         TabIndex        =   19
         Top             =   1680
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
         Width           =   3855
      End
      Begin VB.Label Label6 
         Caption         =   "RTPS"
         Height          =   252
         Left            =   240
         TabIndex        =   29
         Top             =   1320
         Width           =   1332
      End
      Begin VB.Label Lbl_Cuenta 
         Height          =   255
         Left            =   4800
         TabIndex        =   24
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Contable"
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   960
         Width           =   1185
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   650
         Width           =   840
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   14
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
      Height          =   3405
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   10080
      Begin GridEX20.GridEX gexLista 
         Height          =   3135
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   5530
         Version         =   "2.0"
         AllowRowSizing  =   -1  'True
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         ContScroll      =   -1  'True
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
Dim strSQL As String
Dim sTipo As String

Public codigo As String, Descripcion As String
Public scod_fabrica As String

Public Sub HABILITA_DATOS()
    If sTipo <> "U" Then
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
        chk_Remunerativo.Enabled = True
        ChkResu_Subsidio.Enabled = True
    
    txtCodConceptoRTPS.Enabled = True
    Me.txtDesConceptoRTPS.Enabled = True
    Me.chk_CosteoMoOp.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Txt_Concepto.Enabled = False
    txtDes_concepto.Enabled = False
    Txt_cta.Enabled = False
    chk_abre.Enabled = False
    Chk_Calculado.Enabled = False
    chk_prima.Enabled = False
    chk_debe.Enabled = False
    chk_Remunerativo.Enabled = False

    'Txt_Peso.Enabled = False
    
    txtCodConceptoRTPS.Enabled = False
    Me.txtDesConceptoRTPS.Enabled = False
    Me.chk_CosteoMoOp.Enabled = False
        
       
End Sub

Sub CARGA_GRID()

    strSQL = "EXEC Hi_UP_MAN_CONCEPTOS 'V','" & Txt_Tipoplanilla & "','" & Txt_Tipo & "','','','','','','','" & vusu & "','','','','',''"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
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
    
        
    Me.txtCodConceptoRTPS = RTrim(gexLista.Value(gexLista.Columns("Cod_RTPS").Index))
    Me.txtDesConceptoRTPS = RTrim(gexLista.Value(gexLista.Columns("Des_Concepto_RTPS").Index))
    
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

    If RTrim(gexLista.Value(gexLista.Columns("Tareo").Index)) = "S" Then
        Chk_Tareo.Value = Checked
    Else
        Chk_Tareo.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Fijo").Index) = "S" Then
        chk_Fijo.Value = Checked
    Else
        chk_Fijo.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Afecto_Hora").Index) = "S" Then
        chk_Hora.Value = Checked
    Else
        chk_Hora.Value = Unchecked
    End If

    If gexLista.Value(gexLista.Columns("flg_considerado_para_costeo_mo_op").Index) = "S" Then
        chk_CosteoMoOp.Value = Checked
    Else
        chk_CosteoMoOp.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Remunerativo").Index) = "S" Then
        chk_Remunerativo.Value = Checked
    Else
        chk_Remunerativo.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Considerar_Resu_Subsidio").Index) = "S" Then
        ChkResu_Subsidio.Value = Checked
    Else
        ChkResu_Subsidio.Value = Unchecked
    End If
            
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
    Me.Txt_Concepto = ""
    Me.Txt_cta = ""
    Me.txtDes_concepto = ""
    Me.ChkResu_Subsidio.Value = 0
    
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    If Me.txtDes_concepto = "" Then
    End If
End Function

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
        Con.BeginTrans
        
        strSQL = "EXEC Hi_UP_MAN_CONCEPTOS '" & _
        sTipo & "','" & Txt_Tipoplanilla & "','" & Txt_Tipo & _
        "','" & Txt_Concepto & "','" & txtDes_concepto & "','" & IIf(Chk_Calculado, "S", "N") & _
        "','" & Txt_cta & "','" & IIf(chk_abre, "S", "N") & "','" & IIf(chk_debe, "S", "N") & "','" & IIf(chk_prima, "S", "N") & _
        "','" & IIf(chk_Fijo, "S", "N") & "','" & IIf(chk_Hora, "S", "N") & "','" & IIf(Chk_Tareo, "S", "N") & "','" & _
        Me.txtCodConceptoRTPS & "','" & IIf(Me.chk_CosteoMoOp, "S", "N") & "','" & IIf(Me.chk_Remunerativo, "S", "N") & "','" & IIf(Me.ChkResu_Subsidio, "S", "N") & "'"
        
        Con.Execute strSQL
        
        Con.CommitTrans
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub

Sub Eliminar_Datos()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
       
       strSQL = "EXEC Hi_UP_MAN_CONCEPTOS '" & _
        sTipo & "','" & _
        Txt_Tipoplanilla & _
        "','" & Txt_Tipo & _
        "','" & Txt_Concepto & _
        "','" & _
        "','" & _
        "','" & _
        "','" & _
        "','" & _
        "','" & _
        "','" & _
        "','" & _
        "','" & _
        "','" & _
        "',''"

      Con.Execute strSQL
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

Private Sub cmd_Buscar_Click()
CARGA_GRID
Call INHABILITA_DATOS
End Sub

Private Sub Form_Load()
Dim SQL As String
SQL = "select Cod_fabrica from Rh_SegConceptos where Cod_Usuario='" & vusu & "'"
scod_fabrica = Trim(DevuelveCampo(SQL, cCONNECT))
If scod_fabrica = "***" Then
    scod_fabrica = "002"
End If

Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
MantFunc1.FunctionsUser = sSeguridad
FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim SQL As String
If gexLista.RowCount = 0 Then Exit Sub
Frm_ShowMante_Formulas.Stip_Planilla = Txt_Tipoplanilla
Frm_ShowMante_Formulas.sTip_Concepto = Txt_Tipo
Frm_ShowMante_Formulas.sCod_Concepto = gexLista.Value(gexLista.Columns("Cod_Concepto").Index)
Frm_ShowMante_Formulas.Caption = "Concepto :" & gexLista.Value(gexLista.Columns("Descripcion").Index)
SQL = "select Cod_fabrica from Rh_SegConceptos where Cod_Usuario='" & vusu & "'"
scod_fabrica = Trim(DevuelveCampo(SQL, cCONNECT))
If scod_fabrica = "***" Then
    Frm_ShowMante_Formulas.Txtcod_Fabrica = ""
    Frm_ShowMante_Formulas.Txtcod_Fabrica.Enabled = True
    Frm_ShowMante_Formulas.TxtNom_Fabrica.Enabled = True
Else
SQL = "select Nom_Fabrica from tg_empresa where Cod_Fabrica='" & scod_fabrica & "'"
Frm_ShowMante_Formulas.TxtNom_Fabrica = Trim(DevuelveCampo(SQL, cCONNECT))
Frm_ShowMante_Formulas.Txtcod_Fabrica = scod_fabrica
Frm_ShowMante_Formulas.Txtcod_Fabrica.Enabled = False
Frm_ShowMante_Formulas.TxtNom_Fabrica.Enabled = False

End If

Frm_ShowMante_Formulas.CARGA_GRID
Frm_ShowMante_Formulas.Show 1

End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Txt_Concepto.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtDes_concepto.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If ELIMINAR = vbYes Then
                sTipo = "D"
                If VALIDA_DATOS Then
                    Call Eliminar_Datos
                    Call CARGA_GRID
                    sTipo = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                sTipo = ""
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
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
    
    Me.gexLista.Columns("Flg_Afecto_Hora").Caption = "Afecto Hora"
    Me.gexLista.Columns("Flg_Afecto_Hora").Width = "1000"
    
    Me.gexLista.Columns("Flg_Fijo").Caption = "Fijo"
    Me.gexLista.Columns("Flg_Fijo").Width = "800"
    
    Me.gexLista.Columns("Tareo").Caption = "Tareo"
    Me.gexLista.Columns("Tareo").Width = "800"
    
    Me.gexLista.Columns("Flg_Remunerativo").Caption = "Remunerativo"
    Me.gexLista.Columns("Flg_Remunerativo").Width = "800"
    
    
End Sub

Private Sub txtCod_Calidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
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
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Txt_Tipoplanilla.Text) & "' and Cod_Fabrica= '" & scod_fabrica & "' "
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Txt_Tipo.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%'  and Cod_Fabrica= '" & scod_fabrica & "'  ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where  Cod_Fabrica= '" & scod_fabrica & "'  ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipoplanilla = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                      Txt_Tipo.SetFocus
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub


Private Sub txtCodConceptoRTPS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodConceptoRTPS.Text) = "" Then
            Call Me.BuscaConceptoRTPS(3)
        Else
            Call Me.BuscaConceptoRTPS(1)
        End If
    End If
End Sub
Private Sub txtDes_concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub
Private Sub txtDesConceptoRTPS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDesConceptoRTPS.Text) = "" Then
        Call Me.BuscaConceptoRTPS(3)
      Else
         Call Me.BuscaConceptoRTPS(2)
      End If
    End If
End Sub
Public Sub BuscaConceptoRTPS(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_Concepto_RTPS) as 'Codigo' , RTRIM(Des_Concepto_RTPS) AS 'Descripción' FROM RH_Conceptos_Planilla_Electronica WHERE Flg_RTPS='S'"
    Me.txtCodConceptoRTPS = Trim(txtCodConceptoRTPS)
    Me.txtDesConceptoRTPS = Trim(txtDesConceptoRTPS)
    Select Case Opcion
    Case 1: strSQL = strSQL & "AND Cod_Concepto_RTPS   like '%" & Trim(txtCodConceptoRTPS.Text) & "%'  "
    Case 2: strSQL = strSQL & "AND Des_Concepto_RTPS  like '%" & Trim(txtDesConceptoRTPS.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Concepto_RTPS) as 'Codigo' , RTRIM(Des_Concepto_RTPS) AS 'Descripción' FROM RH_Conceptos_Planilla_Electronica WHERE Flg_RTPS='S'  "
    End Select
    
    
    txtCodConceptoRTPS = ""
    txtDesConceptoRTPS = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If codigo <> "" Then
            txtCodConceptoRTPS = RTrim(codigo)
            txtDesConceptoRTPS = RTrim(Descripcion)
            Me.MantFunc1.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
