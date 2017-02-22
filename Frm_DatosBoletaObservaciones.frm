VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_DatosBoletaObservaciones 
   Caption         =   "Datos Boleta"
   ClientHeight    =   4395
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6660
   LinkTopic       =   "Form1"
   ScaleHeight     =   4395
   ScaleWidth      =   6660
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6615
      Begin VB.TextBox Txt_Ano 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1440
         TabIndex        =   17
         Top             =   1320
         Width           =   735
      End
      Begin VB.Frame Frame3 
         Height          =   615
         Left            =   120
         TabIndex        =   14
         Top             =   1680
         Width           =   6255
         Begin MSComCtl2.DTPicker DTInicio 
            Height          =   300
            Left            =   1320
            TabIndex        =   6
            Top             =   190
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   95551489
            CurrentDate     =   38986
         End
         Begin MSComCtl2.DTPicker DTFin 
            Height          =   300
            Left            =   3480
            TabIndex        =   7
            Top             =   195
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   95551489
            CurrentDate     =   38986
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Hasta"
            Height          =   195
            Left            =   2880
            TabIndex        =   16
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Desde"
            Height          =   195
            Left            =   240
            TabIndex        =   15
            Top             =   240
            Width           =   465
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1095
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   6255
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   1995
            TabIndex        =   2
            Top             =   240
            Width           =   3945
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   1275
            MaxLength       =   3
            TabIndex        =   1
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2595
            TabIndex        =   5
            Top             =   555
            Width           =   3345
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1755
            MaxLength       =   4
            TabIndex        =   4
            Top             =   555
            Width           =   780
         End
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1275
            MaxLength       =   1
            TabIndex        =   3
            Top             =   555
            Width           =   420
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   240
            TabIndex        =   12
            Top             =   240
            Width           =   570
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   240
            TabIndex        =   11
            Top             =   560
            Width           =   850
         End
      End
      Begin VB.TextBox Txt_Observaciones 
         Height          =   1095
         Left            =   1440
         MultiLine       =   -1  'True
         TabIndex        =   8
         Top             =   2520
         Width           =   4935
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Periodo"
         Height          =   195
         Left            =   360
         TabIndex        =   18
         Top             =   1350
         Width           =   540
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Observaciones"
         Height          =   195
         Left            =   360
         TabIndex        =   13
         Top             =   2400
         Width           =   1185
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2160
      TabIndex        =   9
      Top             =   3840
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_DatosBoletaObservaciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_DatosBoletaObservaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public scod_fabrica As String
Public fabrica As String
Public snum_corre_planilla As String
Public stip_planilla As String
Public TipoAdd As String
Public saccion As String


Private Sub DTFin_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    KeyCode = 0
    Txt_Observaciones.SetFocus
End If
End Sub

Private Sub DTInicio_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    KeyCode = 0
    DTFin.SetFocus
End If

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub Txt_Ano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    Txt_Observaciones.SetFocus
End If
End Sub

Private Sub Txt_Observaciones_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    FunctButt1.SetFocus
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        TxtTip_Trabajador.SetFocus
    End If
End If


End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    DTInicio.SetFocus
End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
    DTInicio.SetFocus
End If

End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    TxtCod_Trabajador.SetFocus
End If
End Sub
Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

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
    
    Txt_Ano = DevuelveCampo("select dbo.Rh_Encuentra_Periodo_vacaciones('" & scod_fabrica & "','" & stip_planilla & "','" & snum_corre_planilla & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "')", cCONNECT)
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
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


Sub Grabar()
Dim sRows As Integer
Dim SMES As String
Dim SANO As String
On Error GoTo hand


strSQL = "EXEC Rh_Trabajador_observaciones '" & saccion & "','" & scod_fabrica & "','" & stip_planilla & "','" & snum_corre_planilla & _
"','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & DTInicio & "','" & DTFin & "','" & Txt_Ano & "','" & Txt_Observaciones & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "DesaBilita Empleado"
End Sub




