VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Adicionar_Horas 
   Caption         =   "Adicionar Horas Extras"
   ClientHeight    =   4110
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6630
   LinkTopic       =   "Form1"
   ScaleHeight     =   4110
   ScaleWidth      =   6630
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2085
      TabIndex        =   4
      Top             =   3360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Adicionar_Horas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3135
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6615
      Begin VB.TextBox Txt_Descripcion 
         Height          =   285
         Left            =   2400
         TabIndex        =   2
         Top             =   1440
         Width           =   3375
      End
      Begin VB.Frame Fra_TipoTrabajador 
         Enabled         =   0   'False
         Height          =   975
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   6255
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1200
            MaxLength       =   1
            TabIndex        =   5
            Text            =   "E"
            Top             =   555
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1680
            MaxLength       =   4
            TabIndex        =   6
            Top             =   555
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2520
            TabIndex        =   7
            Top             =   555
            Width           =   3105
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   12
            Text            =   "002"
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1920
            TabIndex        =   11
            Text            =   "HIALPESA"
            Top             =   240
            Width           =   3705
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   540
            Width           =   810
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   120
            TabIndex        =   13
            Top             =   225
            Width           =   570
         End
      End
      Begin VB.TextBox Txt_Concepto 
         Height          =   285
         Left            =   1320
         TabIndex        =   1
         Top             =   1440
         Width           =   1095
      End
      Begin VB.TextBox Txt_Cantidad 
         Height          =   300
         Left            =   1320
         TabIndex        =   3
         Text            =   "0"
         Top             =   1800
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker dtpFechaInicio 
         Height          =   300
         Left            =   1320
         TabIndex        =   17
         Top             =   2250
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   16449539
         CurrentDate     =   39107
      End
      Begin MSComCtl2.DTPicker dtpFechaFin 
         Height          =   300
         Left            =   4320
         TabIndex        =   18
         Top             =   2250
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   16449539
         CurrentDate     =   39107
      End
      Begin VB.Label lbl2 
         Caption         =   "Fecha Fin"
         Height          =   255
         Left            =   3360
         TabIndex        =   16
         Top             =   2295
         Width           =   975
      End
      Begin VB.Label lbl1 
         Caption         =   "Fecha Inicio"
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   2295
         Width           =   975
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Concepto"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1440
         Width           =   690
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Cantidad"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   1800
         Width           =   630
      End
   End
End
Attribute VB_Name = "Frm_Adicionar_Horas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd   As String
Public Stip_planilla As String
Public Snum_corre_planilla As String

Private Sub Form_Load()
          dtpFechaFin.Value = Date
          dtpFechaInicio.Value = Date
          
          dtpFechaFin.Value = ""
          dtpFechaInicio.Value = ""
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    Grabar
Case "SALIR"
    Unload Me
End Select

End Sub

Private Sub Text1_Change()

End Sub

Private Sub Txt_Cantidad_GotFocus()
SelectionText Txt_Cantidad
End Sub

Private Sub Txt_Cantidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt1.SetFocus
End If

End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      BUSCA_HORAS (1)
        
End If

End Sub

Private Sub Txt_Descripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
     BUSCA_HORAS (2)
    
    End If

End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    Txt_Concepto.SetFocus
End If

End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
    Txt_Concepto.SetFocus
End If

End Sub
Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' AND cod_fabrica='" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' AND cod_fabrica='" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' AND cod_fabrica='" & Txtcod_Fabrica & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Public Sub BUSCA_HORAS(Tipo As Integer)
Dim strSQL As String
      Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    Select Case Tipo
        Case 1:
              
                    
                    If Tipo = 1 Then
                        oTipo.sQuery = "EXEC RH_BUSCA_CONCEPTOS_HORAS 1,'" & Trim(Txt_Concepto.Text) & "','" & Trim(Txt_Descripcion.Text) & "','" & Txtcod_Fabrica & "'"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    'oTipo.DGridLista.Columns(3).Visible = False
                    oTipo.Show 1
                    If Codigo <> "" Then
                         Me.Txt_Concepto = Trim(Codigo)
                         Me.Txt_Descripcion.Text = Trim(Descripcion)
                         Txt_Cantidad.SetFocus
                         Codigo = "": Descripcion = "": TipoAdd = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
        Case 2, 3:
                                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "EXEC RH_BUSCA_CONCEPTOS_HORAS 2,'" & Txt_Concepto.Text & " ','" & Trim(Txt_Descripcion.Text) & "','" & Txtcod_Fabrica & "'"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns(2).Width = 3500
                    'oTipo.DGridLista.Columns(3).Visible = False
                    oTipo.Show 1
                    If Codigo <> "" Then
                         Me.Txt_Concepto = Trim(Codigo)
                         Me.Txt_Descripcion.Text = Trim(Descripcion)
                         Txt_Cantidad.SetFocus
                         Codigo = "": Descripcion = "": TipoAdd = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    
    End Sub



Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtCod_Trabajador.SetFocus
End If

End Sub


Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

If Txt_Cantidad = 0 Then
    MsgBox "El Importe Debe Ser Mayor A Cero ", vbCritical, "Sistema De Planilla"
    Txt_Cantidad.SetFocus
    Exit Sub
End If

strSQL = "EXEC RH_UP_MAN_REGISTRO_HORAS 'I','" & Stip_planilla & "','" & Snum_corre_planilla & _
"','" & Txtcod_Fabrica & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & _
"','" & Txt_Concepto & "','" & Txt_Cantidad & "','" & vusu & "','" & FixNulos(dtpFechaInicio.Value, vbString) & "','" & FixNulos(dtpFechaFin.Value, vbString) & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "Sistema De Planillas"
End Sub


