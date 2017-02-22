VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Titulacion_Mecheras 
   Caption         =   "Titulacion De Pabileras"
   ClientHeight    =   8805
   ClientLeft      =   3645
   ClientTop       =   1170
   ClientWidth     =   4965
   LinkTopic       =   "Form1"
   ScaleHeight     =   8805
   ScaleWidth      =   4965
   Begin VB.TextBox Txt_Ne_Ali 
      Height          =   285
      Left            =   1200
      TabIndex        =   9
      Text            =   "0"
      Top             =   3000
      Width           =   615
   End
   Begin VB.CommandButton Command2 
      Height          =   300
      Left            =   4440
      Picture         =   "Frm_Uster_Pabileras.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   2280
      Width           =   375
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   495
      Left            =   1800
      TabIndex        =   38
      Top             =   8280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~LIMPIAR~Verdadero~Verdadero~&Limpiar~0~0~1~~0~Falso~Falso~&Limpiar~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Fra_Promedio 
      Height          =   615
      Left            =   0
      TabIndex        =   29
      Top             =   7560
      Width           =   4935
      Begin VB.TextBox Txt_PromPeso 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   600
         TabIndex        =   13
         Top             =   170
         Width           =   735
      End
      Begin VB.TextBox Txt_Pcv 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1800
         TabIndex        =   14
         Top             =   170
         Width           =   735
      End
      Begin VB.TextBox Txt_PNe 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3120
         TabIndex        =   15
         Top             =   170
         Width           =   855
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Peso"
         Height          =   195
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   360
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Cv"
         Height          =   195
         Left            =   1440
         TabIndex        =   31
         Top             =   240
         Width           =   195
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Ne"
         Height          =   195
         Left            =   2760
         TabIndex        =   30
         Top             =   240
         Width           =   210
      End
   End
   Begin VB.Frame Frame3 
      Height          =   7575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4935
      Begin VB.ComboBox Cbo_Medida 
         Height          =   315
         Left            =   2640
         TabIndex        =   4
         Top             =   1320
         Width           =   2055
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1080
         TabIndex        =   34
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Format          =   23986177
         CurrentDate     =   38546
      End
      Begin VB.Frame Fra_la 
         Height          =   5535
         Left            =   120
         TabIndex        =   23
         Top             =   2040
         Width           =   4695
         Begin VB.CommandButton Command1 
            Height          =   300
            Left            =   3360
            Picture         =   "Frm_Uster_Pabileras.frx":01CA
            Style           =   1  'Graphical
            TabIndex        =   37
            Top             =   960
            Width           =   375
         End
         Begin VB.ComboBox cbo_pasos 
            Height          =   315
            Left            =   1080
            TabIndex        =   6
            Top             =   240
            Width           =   3255
         End
         Begin VB.TextBox Txt_Ne 
            Height          =   285
            Left            =   2760
            TabIndex        =   10
            Text            =   "0"
            Top             =   960
            Width           =   615
         End
         Begin VB.TextBox Txt_Muestras 
            Height          =   285
            Left            =   1080
            TabIndex        =   11
            Top             =   1320
            Width           =   615
         End
         Begin VB.TextBox Txt_algodon 
            Height          =   300
            Left            =   1680
            TabIndex        =   8
            Top             =   600
            Width           =   2655
         End
         Begin VB.TextBox txt_calgodon 
            Enabled         =   0   'False
            Height          =   300
            Left            =   1080
            TabIndex        =   7
            Top             =   600
            Width           =   615
         End
         Begin VB.Frame Frame1 
            Height          =   3015
            Left            =   120
            TabIndex        =   24
            Top             =   1560
            Width           =   4215
            Begin GridEX20.GridEX GridEX1 
               Height          =   2775
               Left            =   120
               TabIndex        =   33
               Top             =   120
               Width           =   4095
               _ExtentX        =   7223
               _ExtentY        =   4895
               Version         =   "2.0"
               AutomaticSort   =   -1  'True
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               GroupByBoxVisible=   0   'False
               ColumnHeaderHeight=   285
               IntProp1        =   0
               IntProp2        =   0
               IntProp7        =   0
               ColumnsCount    =   2
               Column(1)       =   "Frm_Uster_Pabileras.frx":0394
               Column(2)       =   "Frm_Uster_Pabileras.frx":045C
               FmtConditionsCount=   1
               FmtCondition(1) =   "Frm_Uster_Pabileras.frx":0500
               FormatStylesCount=   6
               FormatStyle(1)  =   "Frm_Uster_Pabileras.frx":05C4
               FormatStyle(2)  =   "Frm_Uster_Pabileras.frx":06FC
               FormatStyle(3)  =   "Frm_Uster_Pabileras.frx":07AC
               FormatStyle(4)  =   "Frm_Uster_Pabileras.frx":0860
               FormatStyle(5)  =   "Frm_Uster_Pabileras.frx":0938
               FormatStyle(6)  =   "Frm_Uster_Pabileras.frx":09F0
               ImageCount      =   0
               PrinterProperties=   "Frm_Uster_Pabileras.frx":0AD0
            End
         End
         Begin VB.TextBox Txt_Obs 
            Height          =   495
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   12
            Top             =   4800
            Width           =   3975
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Alimentacion"
            Height          =   195
            Left            =   120
            TabIndex        =   40
            Top             =   960
            Width           =   900
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Pasos"
            Height          =   195
            Left            =   120
            TabIndex        =   35
            Top             =   240
            Width           =   435
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Ne Standar"
            Height          =   195
            Left            =   1800
            TabIndex        =   28
            Top             =   960
            Width           =   810
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Muestras"
            Height          =   195
            Left            =   120
            TabIndex        =   27
            Top             =   1320
            Width           =   645
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Material"
            Height          =   195
            Left            =   120
            TabIndex        =   26
            Top             =   600
            Width           =   555
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Observaciones"
            Height          =   195
            Left            =   120
            TabIndex        =   25
            Top             =   4560
            Width           =   1065
         End
      End
      Begin VB.TextBox Txt_Longitud 
         Height          =   285
         Left            =   1080
         TabIndex        =   3
         Text            =   "10"
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox Txt_Desmaquina 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   2
         Top             =   960
         Width           =   2415
      End
      Begin VB.TextBox Txt_Maquina 
         Height          =   285
         Left            =   1080
         TabIndex        =   1
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox Txt_lote 
         Height          =   285
         Left            =   1080
         TabIndex        =   5
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox TxtAbr_Cliente 
         Height          =   285
         Left            =   1080
         MaxLength       =   4
         TabIndex        =   17
         Text            =   "HCOT"
         Top             =   600
         Width           =   555
      End
      Begin VB.TextBox TxtNom_Cliente 
         Height          =   285
         Left            =   1680
         TabIndex        =   16
         Text            =   "COTTON BEL"
         Top             =   600
         Width           =   2415
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "UniMedida"
         Height          =   195
         Left            =   1800
         TabIndex        =   41
         Top             =   1320
         Width           =   765
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   450
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Longitud"
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Maquina"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   960
         Width           =   615
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Lote"
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   1680
         Width           =   315
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   600
         Width           =   480
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1080
      TabIndex        =   36
      Top             =   8280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Uster_Pabileras.frx":0CA8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4080
      Top             =   7920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Titulacion_Mecheras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public STitulacionId As Long
Public salmacen As String
Public Codigo As String
Public Descripcion As String
Dim Strsql As String
Dim SQL As String
Dim SQL1 As String
Public TipoAdd As String
Public Reg As ADODB.Recordset
Public Reg1 As ADODB.Recordset
Public Snum_id As String
Public Vopcion As Boolean
Public StipoTitulo As String
Public PPeso As Double
Public SPPeso As Double
Public Srow As Integer
Public Svalor As Boolean
Public sneact As Double
Public Scolor As Boolean

Private Sub Cbo_Medida_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Cbo_Pasos_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Txt_algodon.SetFocus
End If

End Sub

Private Sub Command1_Click()
frmMan_Peinadoras.Show 1
End Sub

Private Sub Command2_Click()
frmManteMateriaprima.Show 1
End Sub

Private Sub Form_Load()
Me.TxtAbr_Cliente.Tag = "00276"
FillPasos
FillMedida
Svalor = False
Dim fstCustom As JSFormatStyle
Dim fst As JSFormatStyle

Set fstCustom = GridEX1.FormatStyles.Add("Valor")
fstCustom.ForeColor = vbRed

Set fst = GridEX1.FormatStyles.Add("Sinvalor")
fst.ForeColor = &H80000012
        
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
          If VALIDA_DATOS Then
           If SALVAR_CABECERA(txt_calgodon, Txt_Obs, Txt_Ne.Tag) Then
              SALVAR_DETALLE
            Txt_PromPeso = DevuelveCampo("select dbo.Hi_Obtiene_Promedio_Pesos('03','" & Snum_id & "')", cCONNECT)
            Txt_Pcv = DevuelveCampo("select dbo.Hi_Obtiene_CV_Titulacion('03','" & Snum_id & "')", cCONNECT)
            Txt_PNe = DevuelveCampo("select dbo.Hi_Obtiene_Promedio_Ne('03','" & Snum_id & "')", cCONNECT)
           End If
        End If
        FunctButt1.Visible = False
        FunctButt2.Visible = True
        
        FunctButt2.SetFocus
    Case "CANCELAR"
        Vopcion = False
        Unload Me

End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "LIMPIAR"
'    Vopcion = True
'    Unload Me
limpiar
    
End Select
End Sub

Private Sub GridEX1_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
Irow = Row
Srow = Row
If Svalor = False Then
If GridEX1.Columns("Lado").Index = ColIndex Then
   GridEX1.Value(GridEX1.Columns("Lado").Index) = UCase(Trim(GridEX1.Value(GridEX1.Columns("Lado").Index)))
End If

 If Not IsNumeric(GridEX1.Value(GridEX1.Columns("Husos").Index)) Then
    Cancel = True
    Exit Sub
 End If

  
If GridEX1.Value(GridEX1.Columns("Pesos").Index) <> 0 And Txt_Longitud <> "" Then


 If IsNumeric(GridEX1.Value(GridEX1.Columns("Pesos").Index)) Then
    If GridEX1.Columns("Pesos").Index = ColIndex Then
            GridEX1.Value(GridEX1.Columns("NeAct").Index) = Format((DevuelveCampo("Select dbo.HI_ENCUENTRA_EQUIVALENCIA_MTS('" & Txt_Longitud & "','" & Left(Cbo_Medida, 2) & "')", cCONNECT) / GridEX1.Value(GridEX1.Columns("PESOS").Index)) * 0.59, "##.0000")
            'CALCULAR
    End If
 Else
    Cancel = True
    Exit Sub
 End If
 
 End If
 
  If GridEX1.Value(GridEX1.Columns("Pesos").Index) <> 0 And Irow = Txt_Muestras Then
    Txt_Obs.SetFocus
 End If
 
 End If
         
End Sub
Sub CALCULAR()
Svalor = True
Txt_PromPeso = 0
SPPeso = 0
sneact = 0
GridEX1.Row = 1
GridEX1.MoveFirst

If GridEX1.Value(GridEX1.Columns("Pesos").Index) = "" Then Exit Sub
For i = 1 To Srow
    SPPeso = SPPeso + GridEX1.Value(GridEX1.Columns("Pesos").Index)
    sneact = sneact + GridEX1.Value(GridEX1.Columns("NeAct").Index)
    GridEX1.MoveNext
Next
Txt_PromPeso.Text = SPPeso / Srow
Txt_PNe.Text = sneact / Srow
GridEX1.Row = Srow
Svalor = False
End Sub


Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
If Scolor <> False Then

If RowBuffer.Value(GridEX1.Columns("NeAct").Index) >= Txt_Ne * 1.02 Then
    RowBuffer.CellStyle(GridEX1.Columns("NeAct").Index) = "Valor"
End If

If RowBuffer.Value(GridEX1.Columns("NeAct").Index) <= Txt_Ne - (Txt_Ne * 0.02) Then
    RowBuffer.CellStyle(GridEX1.Columns("NeAct").Index) = "Valor"
End If
End If

'If Scolor <> False Then

  '  If GridEX1.Value(GridEX1.Columns("NeAct").Index) >= Txt_Ne * 1.02 And Txt_PromPeso <> 0 Then
 '       RowBuffer.RowStyle = "Valor"
    'End If
    'If GridEX1.Value(GridEX1.Columns("NeAct").Index) <= Txt_Ne - (Txt_Ne * 0.02) And Txt_PromPeso <> 0 Then
        'RowBuffer.RowStyle = "Valor"
   'End If
'End If


End Sub

Private Sub Txt_algodon_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Call BUSCA_MAT_PRIMA("2")
        SendKeys "{TAB}"
    End If

End Sub

Private Sub Txt_calgodon_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Call BUSCA_MAT_PRIMA("2")
        SendKeys "{TAB}"
End If
End Sub

Private Sub Txt_longitud_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Txt_Lote_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Txt_Maquina_KeyPress(KeyAscii As Integer)
   If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
            Txt_Maquina = Format(Txt_Maquina, "00")
            SQL = "select Des_maquina from HI_maquinas_Continuas where cod_Tipo_uster='03' and  cod_maquina='" & Txt_Maquina & "'"
        
            Txt_Desmaquina = Trim(DevuelveCampo(SQL, cCONNECT))
        
            SQL1 = "select cod_almacen from HI_maquinas_Continuas where cod_Tipo_uster='03' and  cod_maquina='" & Txt_Maquina & "'"
            salmacen = Trim(DevuelveCampo(SQL1, cCONNECT))
            
            If Txt_Desmaquina = "" Then
                MsgBox "Pabilera No Existe ........"
                Txt_Maquina.SetFocus
            Else
                SendKeys "{TAB}"
            Exit Sub
            End If
       Else
            
    End If

End Sub

Private Sub Txt_Muestras_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If Txt_Muestras.Text = "" Then
            MsgBox "Debe Ingresar Nº Muestras "
            Exit Sub
        End If
        Txt_PromPeso = 0
        
        Scolor = True
        
        GeneraRecorset_masivo
        
        SendKeys "{TAB}"
Else
    Call SoloNumeros(Txt_Muestras, KeyAscii, True, 4)
End If

End Sub

Private Sub Txt_Ne_Ali_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BUSCA_alimentacion
        SendKeys "{TAB}"
    End If

End Sub

Private Sub Txt_Ne_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BUSCA_STD
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Txt_Obs_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        FunctButt1.SetFocus
    End If
End Sub

Private Sub TxtAbr_Cliente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(TxtAbr_Cliente.Text) = "" Then
            BUSCA_CLIENTE (3)
        Else
            BUSCA_CLIENTE (1)
        End If
End If

End Sub

Private Sub TxtNom_Cliente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(TxtNom_Cliente.Text) = "" Then
            BUSCA_CLIENTE (3)
        Else
            BUSCA_CLIENTE (2)
        End If
    End If
End Sub

Public Sub BUSCA_CLIENTE(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "EXEC HI_BUSCA_CLIENTE 1,'" & Trim(Me.TxtAbr_Cliente.Text) & "',''"
                    Me.TxtNom_Cliente.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
                    If Trim(TxtNom_Cliente.Text) <> "" Then Txt_Maquina.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "EXEC HI_BUSCA_CLIENTE 2,'','" & Trim(TxtNom_Cliente.Text) & "'"
                    Else
                        oTipo.sQuery = "EXEC HI_BUSCA_CLIENTE 3,'',''"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.DGridLista.Columns(2).Width = 3500
                    oTipo.DGridLista.Columns(3).Visible = False
                    oTipo.Show 1
                    If Codigo <> "" Then
                         Me.TxtAbr_Cliente.Text = Trim(Codigo)
                         Me.TxtNom_Cliente.Text = Trim(Descripcion)
                         Me.TxtAbr_Cliente.Tag = Trim(TipoAdd)
                         Txt_Maquina.SetFocus
                         Codigo = "": Descripcion = "": TipoAdd = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    
    End Sub


Sub BUSCA_MAT_PRIMA(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    If Tipo = "1" Then
         oTipo.sQuery = "SELECT cod_Mat_Prima as Codigo, Descripcion FROM hi_materia_primahilados order by cod_mat_prima"
    Else
        oTipo.sQuery = "SELECT cod_Mat_Prima as Codigo, Descripcion FROM hi_materia_primahilados where descripcion like '" & Trim(Txt_algodon.Text) & "%' Order by descripcion"
    End If
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txt_calgodon = Trim(Codigo)
        txt_calgodon.Tag = Trim(Codigo)
        Txt_algodon = Trim(Descripcion)
        Codigo = ""
        Descripcion = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub


Sub BUSCA_STD()
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "Hi_Muestra_Ne_Estandar_Peinadoras '" & txt_calgodon.Text & "','03'"
    
    oTipo.CARGAR_DATOS
    oTipo.DGridLista.Columns(3).Width = 500
    oTipo.DGridLista.Columns(1).Width = 500
    oTipo.Show 1
    
    If Codigo <> "" Then
        Me.Txt_Ne.Tag = Trim(Codigo)
        Me.Txt_Ne.Text = Trim(TipoAdd)
        Codigo = ""
        Descripcion = ""
        TipoAdd = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Sub GeneraRecorset_masivo()
    Set Reg = New ADODB.Recordset
    Reg.ActiveConnection = Nothing
    Reg.CursorType = adOpenStatic
    Reg.CursorLocation = adUseClient
    
    Reg.Fields.Append "Lado", adChar, 5
    Reg.Fields.Append "Husos", adInteger
    Reg.Fields.Append "Pesos", adDouble
    Reg.Fields.Append "NeAct", adDouble
    Reg.Fields.Append "Valor", adInteger
    
    Reg.Open
    
    Set GridEX1.ADORecordset = Reg
    If Txt_Muestras >= 90 Then
    
    For i = 1 To Txt_Muestras
     CargaGrilla_masivo CInt(i)
    Next
    Else
        For i = 1 To Txt_Muestras
        CargaGrilla_masivo 0
        Next
    End If
    
    GridEX1.Columns("Lado").Visible = False
    GridEX1.Columns("valor").Visible = False
    

    'GridEX1.Columns("Valor").CellStyle = "BackPicture"
    
    GridEX1.Columns("Lado").Width = 1000
    GridEX1.Columns("Lado").Caption = "Lado"
    
    GridEX1.Columns("Husos").Width = 1000
    GridEX1.Columns("Husos").Caption = "Huso"

    GridEX1.Columns("Pesos").Width = 1000
    GridEX1.Columns("Pesos").Caption = "Pesos"
    
    GridEX1.Columns("NeAct").Width = 1000
    GridEX1.Columns("NeAct").Caption = "NeAct"
    
    GridEX1.SetFocus
    
End Sub

Sub CargaGrilla_masivo(shuso As Integer)
On Error GoTo Err_CargaGrid

    Reg.AddNew
    Reg.Fields("Lado").Value = "A"
    Reg.Fields("Husos").Value = shuso
    Reg.Fields("Pesos").Value = 0#
    Reg.Fields("NeAct").Value = 0#
    Reg.Fields("Valor").Value = 0
    Reg.Update
    Set GridEX1.ADORecordset = Reg
Exit Sub
Err_CargaGrid:
    ErrorHandler Err, "Err_CargaGrid"
End Sub

Function SALVAR_CABECERA(Salgodon As String, Obs As String, Ne As Double) As Boolean

On Error GoTo hand

    SALVAR_CABECERA = True
    
    Txt_Longitud = DevuelveCampo("Select dbo.HI_ENCUENTRA_EQUIVALENCIA_MTS('" & Txt_Longitud & "','" & Left(Cbo_Medida, 2) & "')", cCONNECT)
    
    SQL = "HI_UP_MAN_TITULACION_PABILERAS 'I','03','0','" & Salgodon & "','" & Txt_lote & "','" & salmacen & _
    "','" & Txt_Maquina & "','" & Txt_Longitud & "','" & Obs & "'," & Ne & ",'" & TxtAbr_Cliente.Tag & "','" & vusu & _
    "','" & vusu & "','" & Left(Cbo_Pasos, 1) & "'," & Txt_Ne_Ali.Tag & ""

    Snum_id = DevuelveCampo(SQL, cCONNECT)
    STitulacionId = Snum_id
    
Exit Function
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "SALVAR_CABECERA MECHERAS"
End Function



Sub SALVAR_DETALLE()
Dim i As Integer
Dim sRows As Integer
On Error GoTo hand
    sRows = Reg.RecordCount
    Reg.MoveFirst
    With Reg
    For i = 1 To sRows
    If CDbl(!Pesos) <> 0# Then
       
    Strsql = "EXEC HI_UP_MAN_DETALLE_OPEND 'I','03','" & CDbl(Snum_id) & "','" & Trim(!Lado) & _
    "',0,'" & !Husos & "','" & CDbl(!Pesos) & "',0"
    End If
   
    Call ExecuteSQL(cCONNECT, Strsql)
    Reg.Delete
    Reg.MoveFirst
    Next
    End With

Exit Sub
hand:
    ErrorHandler Err, "SALVAR_CABECERA"
    Set GridEX1.ADORecordset = Reg
End Sub

Function VALIDA_DATOS() As Boolean
VALIDA_DATOS = True
If Txt_Longitud = "" Then
    MsgBox "Tiene Que Ingresar La Longitud", vbCritical, "Valida Titulacion Pabileras"
    VALIDA_DATOS = False
    Exit Function
End If

If Txt_Ne = "" Then
    MsgBox "Falta Ne Estandar ", vbCritical, "Valida Titulacion Pabileras"
    VALIDA_DATOS = False
    Exit Function
End If

If txt_calgodon = "" Then
    MsgBox "Falta Ingresar La Materia Prima ", vbCritical, "Valida Titulacion Pabileras"
    VALIDA_DATOS = False
    Exit Function
End If
If Txt_Maquina = "" Then
    MsgBox "Falta Ingresar La Maquina ", vbCritical, "Valida Titulacion Pabileras"
    VALIDA_DATOS = False
    Exit Function
End If

End Function

Private Sub FillPasos()
On Error GoTo Fin

    Strsql = "SELECT Cod_Paso, Descripcion FROM HI_PASOS Where Cod_Tipo_Uster='03'"
    
    Set rstAux = CargarRecordSetDesconectado(Strsql, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    Cbo_Pasos.Clear
    
    Do Until .EOF
        Cbo_Pasos.AddItem !Cod_Paso & " " & !Descripcion
        .MoveNext
    Loop
    End With
    If Cbo_Pasos.ListCount > 0 Then Cbo_Pasos.ListIndex = 0
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Cargar Procesos Titulacion"
End Sub

Sub limpiar()
salmacen = ""
Txt_Maquina = ""
Txt_Desmaquina = ""
Txt_Longitud = "10"
Txt_lote = ""
txt_calgodon = ""
Txt_algodon = ""
Txt_Ne = ""
Txt_Muestras = ""
Txt_Obs = ""
GridEX1.ClearFields
Txt_PromPeso = 0
Txt_Pcv = 0
Txt_PNe = 0
Txt_Maquina.SetFocus
Scolor = False
GridEX1.Enabled = True

FunctButt1.Visible = True
FunctButt2.Visible = False


End Sub


Sub BUSCA_alimentacion()
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "Hi_Muestra_Ne_Estandar_Peinadoras '" & txt_calgodon.Text & "','06'"
    
    oTipo.CARGAR_DATOS
    oTipo.DGridLista.Columns(3).Width = 500
    oTipo.DGridLista.Columns(1).Width = 500
    oTipo.Show 1
    
    If Codigo <> "" Then
        Me.Txt_Ne_Ali.Tag = Trim(Codigo)
        Me.Txt_Ne_Ali.Text = Trim(TipoAdd)
        Codigo = ""
        Descripcion = ""
        TipoAdd = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Private Sub FillMedida()
On Error GoTo Fin

    Strsql = "select Cod_UniMed,Descripcion from Hi_Unidades_Medida_Titulacion"
    
    Set rstAux = CargarRecordSetDesconectado(Strsql, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    Cbo_Medida.Clear
    Do Until .EOF
        Cbo_Medida.AddItem !Cod_UniMed & " " & !Descripcion
        .MoveNext
    Loop
    End With
    If Cbo_Medida.ListCount > 0 Then Cbo_Medida.ListIndex = 0
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Cargar Unidades Medidas"
End Sub

