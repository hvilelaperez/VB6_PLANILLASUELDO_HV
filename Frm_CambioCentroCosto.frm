VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_CambioCentroCosto 
   Caption         =   "Cambio de Centro Costo"
   ClientHeight    =   2940
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6135
   LinkTopic       =   "Form1"
   ScaleHeight     =   2940
   ScaleWidth      =   6135
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtSemana 
      Height          =   300
      Left            =   2955
      MaxLength       =   2
      TabIndex        =   4
      Top             =   840
      Width           =   630
   End
   Begin VB.TextBox txtAnhioSem 
      Height          =   285
      Left            =   1275
      MaxLength       =   4
      TabIndex        =   3
      Top             =   840
      Width           =   690
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   2880
      TabIndex        =   6
      Top             =   2160
      Width           =   1320
   End
   Begin VB.Frame famLineaDeProduccion 
      Caption         =   "Linea de Producción"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   990
      Left            =   3360
      TabIndex        =   8
      Top             =   2040
      Width           =   2835
      Begin VB.TextBox txtDescripcionLinea 
         BackColor       =   &H00F3F3F3&
         Height          =   285
         Left            =   90
         TabIndex        =   11
         Top             =   615
         Width           =   2655
      End
      Begin VB.TextBox txtCodLinea 
         Height          =   285
         Left            =   1980
         TabIndex        =   10
         Top             =   270
         Width           =   735
      End
      Begin VB.TextBox txtCodSector 
         Height          =   285
         Left            =   690
         TabIndex        =   9
         Top             =   270
         Width           =   525
      End
      Begin VB.Label Label59 
         AutoSize        =   -1  'True
         Caption         =   "Linea"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1470
         TabIndex        =   13
         Top             =   315
         Width           =   480
      End
      Begin VB.Label Label60 
         AutoSize        =   -1  'True
         Caption         =   "Sector"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   90
         TabIndex        =   12
         Top             =   315
         Width           =   570
      End
   End
   Begin VB.Frame Frame24 
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   5835
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   1770
         TabIndex        =   2
         Top             =   155
         Width           =   3945
      End
      Begin VB.TextBox Txt_centro 
         Height          =   285
         Left            =   1290
         TabIndex        =   1
         Top             =   155
         Width           =   465
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Centro Costo"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   200
         Width           =   915
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1560
      TabIndex        =   5
      Top             =   2145
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   900
      Custom          =   "0~0~GRABAR~Verdadero~Verdadero~Grabar~0~0~1~~0~Falso~Falso~Grabar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      Caption         =   "Semana :"
      Height          =   195
      Left            =   2235
      TabIndex        =   15
      Top             =   885
      Width           =   675
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      Caption         =   "Año:"
      Height          =   195
      Left            =   240
      TabIndex        =   14
      Top             =   885
      Width           =   330
   End
End
Attribute VB_Name = "Frm_CambioCentroCosto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo      As String
Public Descripcion As String
Public TipoAdd     As String
Public strSQL As String
Dim Sopcion As String
Public Scod_via As String
Public Sdes_via As String
Public Snombre_domicilio As String
Public Snumero_domicilio  As String
Public Sinterior_domicilio  As String
Public Scod_zona  As String
Public Sdes_zona  As String
Public Snom_zona_domicilio  As String
Public Sreferencia_domicilio  As String
Public Scod_ubigeo1  As String
Public Sdes_ubigeo1  As String
Public strCod_Fabrica As String
Public strTip_Trabajador As String
Public strCod_Trabajador As String


Private Sub Command1_Click()
Unload Me
End Sub


Private Sub Form_Load()
'Dim sSeguridad  As String
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'FunctButt1.FunctionsUser = sSeguridad
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GRABAR"
        Grabar
        
    
End Select
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then

    Call BuscaCosto(1)
   
End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
End If

End Sub

Public Sub BuscaCosto(Tipo As String)


    Dim oTipo As New frmBusqGeneral3
    Dim RS As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_CenCost as Codigo, Descripcion as Descripcion from Rh_Centros_Costos where Cod_CenCost like '%" & Trim(Txt_Centro.Text) & "%' order by Cod_CenCost"
        
    Else
        oTipo.sQuery = "select Cod_CenCost as Codigo, Descripcion as Descripcion from Rh_Centros_Costos where Descripcion like '%" & Trim(Txt_Descosto.Text) & "%' order by Cod_CenCost"
    
    End If
    
    oTipo.Caption = "Buscar Costo"
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        Txt_Centro.Text = Codigo
        Txt_Descosto.Text = Descripcion
        
        Codigo = "": Descripcion = ""
        'vCod_costo = DevuelveCampo("select Cod_CenCost from Rh_Centros_Costos where Cod_CenCost ='" & Trim(Txt_centro.Text) & "' order by Cod_CenCost", cCONNECT)
        If txtCodSector.Visible = True Then
                txtCodSector.SetFocus
        Else
                FunctButt1.SetFocus
        End If
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set RS = Nothing
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtCodSector_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BuscaLineaDeProduccion
End Sub

Private Sub txtCodLinea_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then BuscaLineaDeProduccion
End Sub

Private Sub txtDescripcionLinea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BuscaLineaDeProduccion
End Sub

Private Sub BuscaLineaDeProduccion()
    If Len(Trim(Txt_Centro.Text)) = 0 Then
        MsgBox "No ha ingresado un Centro de Costo para" & vbNewLine & "hacer la busqueda respectiva", vbExclamation, Empty
        Exit Sub
    End If
    
    Dim iRows As Long
    Dim rstAux As ADODB.Recordset
        
    strSQL = "TG_MUESTRA_LINEAS_PRODUCCION_CENTRO_COSTO '" & Txt_Centro.Text & "'"
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodSector = rstAux!sector
            txtCodLinea = rstAux!Linea
            txtDescripcionLinea = rstAux!Descripcion
            If iRows = 1 Then
                txtCodSector = rstAux!sector
                txtCodLinea = rstAux!Linea
                txtDescripcionLinea = rstAux!Descripcion
            End If
           FunctButt1.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC Rh_up_Trabajador_CentroCosto '" & strCod_Fabrica & "','" & strTip_Trabajador & "','" & strCod_Trabajador & _
"','" & Trim(Txt_Centro.Text) & "','" & Trim(txtCodSector.Text) & " ','" & Trim(txtCodLinea.Text) & "','" & txtAnhioSem & "','" & txtSemana & "','" & vusu & "','" & ComputerName & "'"


Call ExecuteSQL(cCONNECT, strSQL)


Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "Sistema De Planillas"
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
