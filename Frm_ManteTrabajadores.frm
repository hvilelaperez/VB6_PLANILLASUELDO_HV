VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form Frm_ManteTrabajadores 
   ClientHeight    =   7605
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9045
   LinkTopic       =   "Form1"
   ScaleHeight     =   7605
   ScaleWidth      =   9045
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   315
      Left            =   5760
      TabIndex        =   54
      Top             =   7065
      Width           =   1605
      _ExtentX        =   2831
      _ExtentY        =   556
      _Version        =   393216
      CheckBox        =   -1  'True
      Format          =   23855105
      CurrentDate     =   39041
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1500
      TabIndex        =   30
      Top             =   7065
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~1~~0~False~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~1~0~3~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   7095
      Left            =   45
      TabIndex        =   0
      Top             =   -30
      Width           =   8775
      Begin VB.CommandButton cmdBuscarCargo 
         Caption         =   "..."
         Height          =   285
         Left            =   6900
         TabIndex        =   53
         Tag             =   "..."
         Top             =   1680
         Width           =   300
      End
      Begin VB.CheckBox Chk_Familia 
         Caption         =   "Asigancion Familiar"
         Height          =   255
         Left            =   6360
         TabIndex        =   52
         Top             =   2040
         Width           =   1935
      End
      Begin VB.Frame Frame4 
         Height          =   615
         Left            =   360
         TabIndex        =   49
         Top             =   5640
         Width           =   8295
         Begin VB.ComboBox Cbo_Condicion 
            Height          =   315
            Left            =   1440
            TabIndex        =   51
            Top             =   200
            Width           =   3135
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Condicion:"
            Height          =   195
            Left            =   120
            TabIndex        =   50
            Top             =   240
            Width           =   750
         End
      End
      Begin VB.CheckBox CHK_SCRT 
         Caption         =   "Scrt"
         Height          =   255
         Left            =   5160
         TabIndex        =   48
         Top             =   2040
         Width           =   1095
      End
      Begin VB.Frame Frame3 
         Height          =   735
         Left            =   360
         TabIndex        =   45
         Top             =   6240
         Width           =   8295
         Begin VB.TextBox Txt_Adelanto_Quincena 
            Height          =   285
            Left            =   1440
            TabIndex        =   47
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Quincena"
            Height          =   195
            Left            =   120
            TabIndex        =   46
            Top             =   240
            Width           =   690
         End
      End
      Begin VB.TextBox Txt_Autogenerado 
         Height          =   285
         Left            =   1920
         TabIndex        =   44
         Top             =   2040
         Width           =   3135
      End
      Begin VB.TextBox Txt_Cargo 
         Height          =   285
         Left            =   2760
         TabIndex        =   42
         Top             =   1680
         Width           =   3975
      End
      Begin VB.TextBox Txt_Codcargo 
         Height          =   285
         Left            =   1920
         TabIndex        =   41
         Top             =   1680
         Width           =   855
      End
      Begin VB.Frame Frame1 
         Height          =   735
         Left            =   360
         TabIndex        =   37
         Top             =   4920
         Width           =   8295
         Begin VB.ComboBox Cbo_Categoria 
            Height          =   315
            Left            =   1440
            TabIndex        =   39
            Top             =   240
            Width           =   3135
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Categoria"
            Height          =   195
            Left            =   120
            TabIndex        =   38
            Top             =   240
            Width           =   675
         End
      End
      Begin VB.ComboBox Cbo_Moneda 
         Height          =   315
         Left            =   1920
         TabIndex        =   14
         Top             =   4560
         Width           =   2535
      End
      Begin VB.TextBox Txt_Cuenta_cts 
         Height          =   285
         Left            =   5400
         TabIndex        =   13
         Top             =   4200
         Width           =   3135
      End
      Begin VB.TextBox Txt_Banco_cts 
         Height          =   285
         Left            =   2760
         TabIndex        =   12
         Top             =   4200
         Width           =   1695
      End
      Begin VB.TextBox Txt_CodBanco_cts 
         Height          =   285
         Left            =   1920
         TabIndex        =   11
         Top             =   4200
         Width           =   855
      End
      Begin VB.TextBox Txt_centro 
         Height          =   285
         Left            =   1920
         TabIndex        =   4
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   3120
         TabIndex        =   32
         Top             =   1320
         Width           =   3615
      End
      Begin VB.Frame Fra_Cuspp 
         Height          =   735
         Left            =   360
         TabIndex        =   27
         Top             =   3000
         Width           =   8175
         Begin VB.TextBox txtDescripcion 
            Height          =   285
            Left            =   4320
            TabIndex        =   7
            Top             =   240
            Width           =   2295
         End
         Begin VB.TextBox Txt_Codigo 
            Height          =   285
            Left            =   3480
            MaxLength       =   3
            TabIndex        =   6
            Top             =   240
            Width           =   855
         End
         Begin VB.TextBox Txt_Cuspp 
            Height          =   285
            Left            =   1560
            TabIndex        =   5
            Top             =   240
            Width           =   1455
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Afp"
            Height          =   195
            Left            =   3120
            TabIndex        =   29
            Top             =   240
            Width           =   240
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Cuspp"
            Height          =   195
            Left            =   120
            TabIndex        =   28
            Top             =   240
            Width           =   450
         End
      End
      Begin VB.TextBox Txt_Trabajador 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2880
         TabIndex        =   26
         Top             =   240
         Width           =   4815
      End
      Begin VB.TextBox Txt_Codigo_Trabajador 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1920
         TabIndex        =   25
         Top             =   240
         Width           =   975
      End
      Begin VB.Frame Fra_Sistema 
         Caption         =   "Sistema De Pensiones"
         Height          =   615
         Left            =   360
         TabIndex        =   16
         Top             =   2400
         Width           =   8175
         Begin VB.OptionButton Opt_Afp 
            Caption         =   "Afp"
            Height          =   255
            Left            =   1560
            TabIndex        =   18
            Top             =   240
            Value           =   -1  'True
            Width           =   1455
         End
         Begin VB.OptionButton Opt_Snp 
            Caption         =   "Snp"
            Height          =   255
            Left            =   3000
            TabIndex        =   17
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1920
         TabIndex        =   1
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox Txt_Documento 
         Height          =   285
         Left            =   2520
         TabIndex        =   2
         Top             =   960
         Width           =   1575
      End
      Begin VB.TextBox Txt_Numero 
         Height          =   285
         Left            =   4560
         TabIndex        =   3
         Top             =   960
         Width           =   2175
      End
      Begin VB.TextBox Txt_CodBanco 
         Height          =   285
         Left            =   1920
         TabIndex        =   8
         Top             =   3840
         Width           =   855
      End
      Begin VB.TextBox Txt_Banco 
         Height          =   285
         Left            =   2760
         TabIndex        =   9
         Top             =   3840
         Width           =   1695
      End
      Begin VB.TextBox Txt_Cuenta 
         Height          =   285
         Left            =   5400
         TabIndex        =   10
         Top             =   3840
         Width           =   3135
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1920
         TabIndex        =   15
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   23855105
         CurrentDate     =   38785
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Autogenerado"
         Height          =   195
         Left            =   360
         TabIndex        =   43
         Top             =   2040
         Width           =   1005
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Cargo"
         Height          =   195
         Left            =   360
         TabIndex        =   40
         Top             =   1680
         Width           =   420
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
         Height          =   195
         Left            =   360
         TabIndex        =   35
         Top             =   4560
         Width           =   585
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Cts:"
         Height          =   195
         Left            =   4560
         TabIndex        =   34
         Top             =   4200
         Width           =   825
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Banco Deposito Cts"
         Height          =   195
         Left            =   360
         TabIndex        =   33
         Top             =   4200
         Width           =   1410
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Centro Costo"
         Height          =   195
         Left            =   360
         TabIndex        =   31
         Top             =   1320
         Width           =   915
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   360
         TabIndex        =   24
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Nacimiento"
         Height          =   195
         Left            =   360
         TabIndex        =   23
         Top             =   600
         Width           =   1290
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo Documento"
         Height          =   255
         Left            =   360
         TabIndex        =   22
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nº"
         Height          =   195
         Left            =   4200
         TabIndex        =   21
         Top             =   1320
         Width           =   180
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Banco Deposito"
         Height          =   195
         Left            =   360
         TabIndex        =   20
         Top             =   3840
         Width           =   1140
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta:"
         Height          =   195
         Left            =   4560
         TabIndex        =   19
         Top             =   3840
         Width           =   555
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   4125
      TabIndex        =   36
      Top             =   7080
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~True~True~&Salir~0~0~1~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_ManteTrabajadores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public DESCRIPCION As String
Public Scod_Fabrica As String
'Dim rstAux As ADODB.Recordset
Dim strSQL As String
Public SAfp As String
Public SSnp As String
Public fabrica As String
Public fabrica_desc As String

Private Sub Cbo_Categoria_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
   Txt_Adelanto_Quincena.SetFocus
End If

End Sub

Private Sub Cbo_Moneda_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Cbo_Categoria.SetFocus
End If

End Sub

Private Sub cmdBuscarCargo_Click()
Load Frm_Cargos_Trabajadores
Frm_Cargos_Trabajadores.txtFabrica.Text = fabrica
Frm_Cargos_Trabajadores.txtFabrica_Descripcion.Text = fabrica_desc
 Frm_Cargos_Trabajadores.Show vbModal
End Sub

Private Sub Form_Load()
FillMoneda
FillCategoria
FillCondicion
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
        Grabar

Case "CANCELAR"
    Unload Me

End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Unload Me
End Sub

Private Sub Opt_Afp_Click()
Fra_Cuspp.Visible = True
SAfp = "S"
SSnp = "N"
Txt_Cuspp.SetFocus


End Sub

Private Sub Opt_Snp_Click()
Fra_Cuspp.Visible = False
SAfp = "N"
SSnp = "S"
'Txt_CodBanco.SetFocus
End Sub

Private Sub Text1_Change()

End Sub

Private Sub Txt_Adelanto_Quincena_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Adelanto_Quincena.Text) <> "" Then Me.FunctButt1.SetFocus
    Else
        Call SoloNumeros(Me.Txt_Adelanto_Quincena, KeyAscii, True, 2)
    End If

End Sub

Private Sub Txt_Autogenerado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Opt_Afp.SetFocus
End If
End Sub

Private Sub Txt_Banco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_banco 2
    Txt_Cuenta.SetFocus
End If

End Sub

Private Sub Txt_Cargo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCargo 2
    Txt_Autogenerado.SetFocus
End If
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    Txt_Codcargo.SetFocus
Else
    BuscaCosto 2
End If
End Sub

Private Sub Txt_CodBanco_cts_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_banco_cts (1)
    If Txt_CodBanco_cts = "" Then Busca_banco_cts (2)
    Txt_Cuenta_cts.SetFocus
End If

End Sub

Private Sub Txt_CodBanco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_banco (1)
    If Txt_CodBanco = "" Then Busca_banco (2)
    Txt_Cuenta.SetFocus
End If

End Sub

Private Sub Txt_Codcargo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Txt_Codcargo = "" Then
        BuscaCargo 2
    Else
        BuscaCargo 1
    End If
    Txt_Autogenerado.SetFocus
End If
 



End Sub

Private Sub Txt_Codigo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Txt_Codigo <> "" Then
        BUSCA_Afp (1)
    Else
        BUSCA_Afp (2)
    End If
    Txt_CodBanco.SetFocus
End If
End Sub


Private Sub Txt_Cuenta_cts_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Cbo_Moneda.SetFocus
End If
End Sub

Private Sub Txt_Cuenta_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_CodBanco_cts.SetFocus
End If

End Sub

Private Sub Txt_Cuspp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_Codigo.SetFocus
End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
End If

End Sub

Private Sub Txt_Documento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BUSCA_TIPO (1)
End If

End Sub

Private Sub Txt_Numero_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_centro.SetFocus
End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BUSCA_TIPO (2)
    Txt_Numero.SetFocus
End If
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BUSCA_Afp (2)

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
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Afp as 'Código', Descripción as 'Descripción' FROM Rh_Afp_Personal WHERE Descripción LIKE '%" & Trim(Me.txtDescripcion.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Cod_Afp as 'Código', Descripción AS 'Descripción' FROM Rh_Afp_Personal ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Codigo = Trim(Codigo)
                        Me.txtDescripcion = Trim(DESCRIPCION)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub


Public Sub BuscaCosto(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_centro = Trim(Txt_centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_centro & "','" & Txt_Descosto & "','" & Scod_Fabrica & "'"
    
    Txt_centro = ""
    Txt_centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_centro = Trim(rstAux!cod_Cencost)
            Txt_centro.Tag = Trim(rstAux!cod_Cencost)
            Txt_Descosto = Trim(rstAux!DESCRIPCION)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Centro De costo (" & Opcion & ")"
End Sub



Public Sub BUSCA_TIPO(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_centro = Trim(Txt_centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_TipoDocumento '" & Opcion & "','" & Txt_Tipo & "','" & Txt_Documento & "'"
    
    Txt_Tipo = ""
    Txt_Documento.Tag = ""
    Txt_Documento = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_TipoDocIde").Caption = "Codigo"
        .DGridLista.Columns("Cod_TipoDocIde").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Tipo Documento"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Tipo = Trim(rstAux!Cod_TipoDocIde)
            Txt_Tipo.Tag = Trim(rstAux!Cod_TipoDocIde)
            Txt_Documento = Trim(rstAux!DESCRIPCION)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Tipo Documento (" & Opcion & ")"
End Sub


Public Sub Busca_banco(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_centro = Trim(Txt_centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_Banco '" & Opcion & "','" & Txt_CodBanco & "','" & Txt_Banco & "'"
    
    Txt_CodBanco = ""
    Txt_CodBanco.Tag = ""
    Txt_Banco = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Banco").Caption = "Codigo"
        .DGridLista.Columns("Cod_Banco").Width = 700
        .DGridLista.Columns("Nom_Banco").Caption = "Banco"
        .DGridLista.Columns("Nom_Banco").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodBanco = Trim(rstAux!Cod_Banco)
            Txt_CodBanco.Tag = Trim(rstAux!Cod_Banco)
            Txt_Banco = Trim(rstAux!Nom_Banco)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Banco (" & Opcion & ")"
End Sub


Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC Rh_UpActualiza_Operario '" & Scod_Fabrica & "','" & Left(Txt_Codigo_Trabajador, 1) & "','" & Right(Txt_Codigo_Trabajador, 4) & _
"','" & Txt_centro & "','" & Txt_Codigo & "','" & SSnp & _
"','" & SAfp & "','" & Txt_Cuspp & "','" & Txt_CodBanco & "','" & Txt_Cuenta & "','" & DTPicker1 & "','" & Txt_Tipo & "','" & Txt_Numero & _
"','" & Txt_CodBanco_cts & "','" & Txt_Cuenta_cts & "','" & Left(Cbo_Moneda, 3) & _
"','" & Txt_Autogenerado & "','" & Left(Cbo_Categoria, 3) & "','" & Txt_Adelanto_Quincena & "','" & Txt_Codcargo & "','" & Left(Cbo_Condicion, 2) & "','" & IIf(CHK_SCRT, "S", "N") & "','" & IIf(Chk_Familia, "S", "N") & "','" & vusu & "'"



    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "Sistema De Planillas"
End Sub

Private Sub FillMoneda()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Cod_Moneda,Nom_Moneda as Descripcion from tg_moneda"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Moneda.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Moneda.AddItem !Cod_Moneda & " " & !DESCRIPCION
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Moneda.ListCount > 0 Then Cbo_Moneda.ListIndex = 0
    Set rstAux = Nothing
End Sub




Public Sub Busca_banco_cts(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_centro = Trim(Txt_centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_Banco '" & Opcion & "','" & Txt_CodBanco_cts & "','" & Txt_Banco_cts & "'"
    
    Txt_CodBanco_cts = ""
    Txt_CodBanco_cts.Tag = ""
    Txt_Banco_cts = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Banco").Caption = "Codigo"
        .DGridLista.Columns("Cod_Banco").Width = 700
        .DGridLista.Columns("Nom_Banco").Caption = "Banco"
        .DGridLista.Columns("Nom_Banco").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodBanco_cts = Trim(rstAux!Cod_Banco)
            Txt_CodBanco_cts.Tag = Trim(rstAux!Cod_Banco)
            Txt_Banco_cts = Trim(rstAux!Nom_Banco)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Banco (" & Opcion & ")"
End Sub




Private Sub FillCategoria()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select Codigo_Categoria,Descripcion as Descripcion from Rh_Categoria_Personal"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Categoria.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Categoria.AddItem !Codigo_Categoria & " " & !DESCRIPCION
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Categoria.ListCount > 0 Then Cbo_Categoria.ListIndex = 0
    Set rstAux = Nothing
End Sub

Public Sub BuscaCargo(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Codcargo = Trim(Txt_Codcargo)
    Txt_Cargo = Trim(Txt_Cargo)
    
    strSQL = "Rh_Muestra_Cargo '" & Opcion & "','" & Scod_Fabrica & "','" & Txt_Codcargo & "','" & Txt_Cargo & "'"
    
    Txt_Codcargo = ""
    Txt_Codcargo.Tag = ""
    Txt_Cargo = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Ocupacion").Caption = "Codigo"
        .DGridLista.Columns("Cod_Ocupacion").Width = 700
        .DGridLista.Columns("Des_Ocupacion").Caption = "Centro Costo"
        .DGridLista.Columns("Des_Ocupacion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Codcargo = Trim(rstAux!Cod_Ocupacion)
            Txt_Codcargo.Tag = Trim(rstAux!Cod_Ocupacion)
            Txt_Cargo = Trim(rstAux!des_ocupacion)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Cargo (" & Opcion & ")"
End Sub

Private Sub FillCondicion()
Dim rstAux As ADODB.Recordset
    
    strSQL = "select CodTipoTraba,Descripcion as Descripcion from Rh_Condicion_Trabajador"
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Condicion.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Condicion.AddItem !CodTipoTraba & " " & !DESCRIPCION
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Condicion.ListCount > 0 Then Cbo_Condicion.ListIndex = -1
    Set rstAux = Nothing
End Sub

