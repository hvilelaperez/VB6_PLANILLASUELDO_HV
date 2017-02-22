VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "gridex20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMante_Afp 
   Caption         =   "Mantenimiento De Afp"
   ClientHeight    =   7005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8010
   LinkTopic       =   "Form1"
   ScaleHeight     =   7005
   ScaleWidth      =   8010
   StartUpPosition =   2  'CenterScreen
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   4350
      TabIndex        =   6
      Top             =   6420
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmMante_Afp.frx":0000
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
      Height          =   2040
      Left            =   0
      TabIndex        =   7
      Top             =   4290
      Width           =   7965
      Begin VB.TextBox Txt_Codigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         MaxLength       =   3
         TabIndex        =   16
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txt_comision_mixta 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         TabIndex        =   14
         Top             =   1620
         Width           =   975
      End
      Begin VB.TextBox Txt_Comision 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         TabIndex        =   5
         Top             =   1290
         Width           =   975
      End
      Begin VB.TextBox Txt_Seguro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3480
         TabIndex        =   4
         Top             =   960
         Width           =   975
      End
      Begin VB.TextBox Txt_Aporte 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         TabIndex        =   3
         Top             =   960
         Width           =   975
      End
      Begin MSComCtl2.DTPicker DtAnoMes 
         Height          =   300
         Left            =   1800
         TabIndex        =   2
         Top             =   600
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   93650947
         CurrentDate     =   38783
      End
      Begin VB.TextBox txtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2790
         TabIndex        =   1
         Top             =   240
         Width           =   5115
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Comision Mixta"
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   1650
         Width           =   1050
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Seguro"
         Height          =   195
         Left            =   2880
         TabIndex        =   13
         Top             =   960
         Width           =   510
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Aporte"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   960
         Width           =   465
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Comision Flujo"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1320
         Width           =   1005
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   600
         Width           =   630
      End
      Begin VB.Label Lbl_Cuenta 
         Height          =   255
         Left            =   4680
         TabIndex        =   9
         Top             =   840
         Width           =   1455
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Width           =   495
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
      Height          =   795
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   7920
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "Buscar"
         Height          =   375
         Left            =   6810
         TabIndex        =   25
         Top             =   270
         Width           =   1065
      End
      Begin VB.TextBox txtmes 
         Height          =   315
         Left            =   5820
         TabIndex        =   22
         Top             =   300
         Width           =   885
      End
      Begin VB.TextBox txtano 
         Height          =   315
         Left            =   4560
         TabIndex        =   21
         Top             =   300
         Width           =   855
      End
      Begin VB.TextBox txt_desafp 
         Height          =   315
         Left            =   1470
         TabIndex        =   20
         Top             =   300
         Width           =   2625
      End
      Begin VB.TextBox txt_codafp 
         Height          =   315
         Left            =   390
         TabIndex        =   19
         Top             =   300
         Width           =   1065
      End
      Begin VB.Label Label9 
         Caption         =   "Mes"
         Height          =   315
         Left            =   5430
         TabIndex        =   24
         Top             =   300
         Width           =   375
      End
      Begin VB.Label Label8 
         Caption         =   "Año"
         Height          =   255
         Left            =   4200
         TabIndex        =   23
         Top             =   300
         Width           =   345
      End
      Begin VB.Label Label7 
         Caption         =   "Afp:"
         Height          =   315
         Left            =   90
         TabIndex        =   18
         Top             =   360
         Width           =   1095
      End
   End
   Begin GridEX20.GridEX gexLista 
      Height          =   3465
      Left            =   30
      TabIndex        =   17
      Top             =   810
      Width           =   7920
      _ExtentX        =   13970
      _ExtentY        =   6112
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
      FormatStyle(1)  =   "FrmMante_Afp.frx":01A6
      FormatStyle(2)  =   "FrmMante_Afp.frx":02DE
      FormatStyle(3)  =   "FrmMante_Afp.frx":038E
      FormatStyle(4)  =   "FrmMante_Afp.frx":0442
      FormatStyle(5)  =   "FrmMante_Afp.frx":051A
      FormatStyle(6)  =   "FrmMante_Afp.frx":05D2
      FormatStyle(7)  =   "FrmMante_Afp.frx":06B2
      ImageCount      =   0
      PrinterProperties=   "FrmMante_Afp.frx":06D2
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   4800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMante_Afp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Dim sTipo As String



Public Sub HABILITA_DATOS()
    If sTipo = "U" Then
        Txt_Codigo.Enabled = False
        Me.txtDescripcion.Enabled = False
        DtAnoMes.Enabled = True
        Txt_Aporte.Enabled = True
        Txt_Comision.Enabled = True
        Txt_Seguro.Enabled = True
        txt_comision_mixta.Enabled = True
        Txt_Codigo.Enabled = True
        Me.txtDescripcion.Enabled = True
        
    End If
    
    If sTipo = "I" Then
    
        Txt_Codigo.Enabled = True
        Me.txtDescripcion.Enabled = True
        DtAnoMes.Enabled = True
        Txt_Aporte.Enabled = True
        Txt_Comision.Enabled = True
        Txt_Seguro.Enabled = True
        txt_comision_mixta.Enabled = True
        
    End If
    
    If sTipo = "D" Then
    
        Txt_Codigo.Enabled = False
        Me.txtDescripcion.Enabled = False
        DtAnoMes.Enabled = False
        Txt_Aporte.Enabled = False
        Txt_Comision.Enabled = False
        Txt_Seguro.Enabled = False
        txt_comision_mixta.Enabled = False
        
    End If
    
    If sTipo = "M" Then
        
        Txt_Codigo.Enabled = False
        Me.txtDescripcion.Enabled = False
        DtAnoMes.Enabled = False
        Txt_Aporte.Enabled = False
        Txt_Comision.Enabled = False
        Txt_Seguro.Enabled = False
        txt_comision_mixta.Enabled = False
        
    End If
    

End Sub
        
Public Sub INHABILITA_DATOS()
    Txt_Codigo.Enabled = False
    txtDescripcion.Enabled = False
    DtAnoMes.Enabled = False
    Txt_Aporte.Enabled = False
    Txt_Comision.Enabled = False
    Txt_Seguro.Enabled = False
    txt_comision_mixta.Enabled = False
    
End Sub

Sub CARGA_GRID()

    strSQL = "EXEC Rh_Sm_Muestra_afp '" & Trim(txtano.Text) & "','" & Trim(txtmes.Text) & "','" & Trim(txt_codafp.Text) & "' "
    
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
    Me.Txt_Codigo = gexLista.Value(gexLista.Columns("Cod_Afp").Index)
    Me.txtDescripcion = gexLista.Value(gexLista.Columns("Descripcion").Index)
    Txt_Aporte = gexLista.Value(gexLista.Columns("Aporte").Index)
    Txt_Comision = gexLista.Value(gexLista.Columns("Comision").Index)
    txt_comision_mixta = gexLista.Value(gexLista.Columns("Comision_mixta").Index)
    Txt_Seguro = gexLista.Value(gexLista.Columns("Seguro").Index)
    
    If gexLista.Value(gexLista.Columns("Mes").Index) <> "" Then
    DtAnoMes.Value = "01" & "/" & gexLista.Value(gexLista.Columns("Mes").Index) & "/" & gexLista.Value(gexLista.Columns("Ano").Index)
    End If
    
        
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
    Txt_Codigo = ""
    txtDescripcion = ""
    Txt_Aporte = 0
    Txt_Comision = 0
    Txt_Seguro = 0
    txt_comision_mixta = 0
    
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    If Me.txtDescripcion = "" Then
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
        
        strSQL = "EXEC RH_UP_MAN_AFP '" & _
        sTipo & "','" & Txt_Codigo & "','" & Format(DtAnoMes, "yyyy") & _
        "','" & Format(DtAnoMes, "mm") & "','" & Txt_Aporte & _
        "','" & Txt_Seguro & "','" & Txt_Comision & "','" & Trim(txt_comision_mixta.Text) & "'"
        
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
    
        strSQL = "EXEC RH_UP_MAN_AFP '" & _
        sTipo & "','" & Txt_Codigo & "','" & Format(DtAnoMes, "yyyy") & _
        "','" & Format(DtAnoMes, "mm") & "','" & Txt_Aporte & _
        "','" & Txt_Seguro & "','" & Txt_Comision & "','" & Trim(txt_comision_mixta.Text) & "'"
        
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


Private Sub cmd_Buscar_Click()
CARGA_GRID
Call INHABILITA_DATOS
End Sub

Private Sub CmdBuscar_Click()
CARGA_GRID
End Sub

Private Sub DtAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Load()
CARGA_GRID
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
            Txt_Codigo.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtDescripcion.SetFocus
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
   
    
    Me.gexLista.Columns("Cod_Afp").Caption = "Codigo"
    Me.gexLista.Columns("Cod_Afp").Width = "800"
    
    Me.gexLista.Columns("Ano").Caption = "Año"
    Me.gexLista.Columns("Ano").Width = "500"
    
    Me.gexLista.Columns("Mes").Caption = "Mes"
    Me.gexLista.Columns("Mes").Width = "500"
    
    Me.gexLista.Columns("Descripcion").Caption = "Descripcion"
    Me.gexLista.Columns("Descripcion").Width = "2000"
    
    Me.gexLista.Columns("Aporte").Caption = "Aporte"
    Me.gexLista.Columns("Aporte").Width = "900"
    
    Me.gexLista.Columns("Seguro").Caption = "Seguro"
    Me.gexLista.Columns("Seguro").Width = "900"
    
    Me.gexLista.Columns("Comision").Caption = "Comision"
    Me.gexLista.Columns("Comision").Width = "900"
    
    Me.gexLista.Columns("Comision_mixta").Caption = "Comision Mixta"
    Me.gexLista.Columns("Comision_mixta").Width = "900"
        
    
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



Private Sub txtDes_canilla_KeyPress(KeyAscii As Integer)
End Sub



Private Sub Txt_Aporte_GotFocus()
SelectionText Txt_Aporte
End Sub

Private Sub Txt_Aporte_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txt_codafp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Call BUSCA_Afp_bus(1)
End If

End Sub

Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then
'    BUSCA_Afp (1)
'    'DtAnoMes.SetFocus
'    CmdBuscar.SetFocus
'End If
End Sub

Private Sub Txt_Comision_GotFocus()
SelectionText Txt_Comision
End Sub

Private Sub Txt_Comision_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    MantFunc1.SetFocus
End If

End Sub

Private Sub txt_desafp_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    BUSCA_Afp_bus (2)
    'DtAnoMes.SetFocus
    CmdBuscar.SetFocus
End If


End Sub

Private Sub Txt_Seguro_GotFocus()
SelectionText Txt_Seguro
End Sub

Private Sub Txt_Seguro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txtano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 CmdBuscar.SetFocus
End If

End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BUSCA_Afp (2)
    DtAnoMes.SetFocus
End If
End Sub

Public Sub BUSCA_Afp(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Afp_Personal WHERE Cod_Afp = '" & Trim(Me.Txt_Codigo.Text) & "'"
                    
                    Me.txtDescripcion = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Afp as 'Código', Descripción as 'Descripción' FROM Rh_Afp_Personal WHERE Descripción LIKE '%" & Trim(Me.txtDescripcion.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Cod_Afp as 'Código', Descripción AS 'Descripción' FROM Rh_Afp_Personal ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Codigo = Trim(Codigo)
                        Me.txtDescripcion = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_Afp_bus(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Afp_Personal WHERE Cod_Afp = '" & Trim(Me.txt_codafp.Text) & "'"
                    
                    Me.txtDescripcion = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Afp as 'Código', Descripción as 'Descripción' FROM Rh_Afp_Personal WHERE Descripción LIKE '%" & Trim(txt_desafp.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Cod_Afp as 'Código', Descripción AS 'Descripción' FROM Rh_Afp_Personal ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Codigo = Trim(Codigo)
                        Me.txtDescripcion = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub
Private Sub txtmes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
     CmdBuscar.SetFocus
    End If

End Sub
