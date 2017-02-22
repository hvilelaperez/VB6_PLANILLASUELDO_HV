VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCCReportexDespacho 
   Caption         =   "Segundas x Rango Fecha Despacho"
   ClientHeight    =   3630
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7215
   LinkTopic       =   "Form1"
   ScaleHeight     =   3630
   ScaleWidth      =   7215
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCancelacion 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   2280
      TabIndex        =   40
      Top             =   1680
      Visible         =   0   'False
      Width           =   4575
      Begin MSComCtl2.DTPicker DTPFecFin 
         Height          =   300
         Left            =   1920
         TabIndex        =   41
         Top             =   600
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   529
         _Version        =   393216
         Format          =   55312385
         CurrentDate     =   38266
      End
      Begin MSComCtl2.DTPicker DTPFecIni 
         Height          =   300
         Left            =   1920
         TabIndex        =   44
         Top             =   240
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   529
         _Version        =   393216
         Format          =   55312385
         CurrentDate     =   38266
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Inicial"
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
         Left            =   600
         TabIndex        =   43
         Top             =   330
         Width           =   960
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Final"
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
         Left            =   600
         TabIndex        =   42
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.Frame FraEstiloCliente 
      Height          =   615
      Left            =   2280
      TabIndex        =   31
      Top             =   1440
      Visible         =   0   'False
      Width           =   4575
      Begin VB.TextBox TxtCodEst_Cli 
         Height          =   285
         Left            =   2400
         TabIndex        =   38
         Top             =   200
         Width           =   1275
      End
      Begin VB.TextBox TxtDes_TemCli 
         Height          =   285
         Left            =   840
         TabIndex        =   36
         Top             =   1680
         Width           =   3600
      End
      Begin VB.TextBox Txtcod_TemCli 
         Height          =   285
         Left            =   120
         TabIndex        =   35
         Top             =   1680
         Width           =   675
      End
      Begin VB.TextBox TxtNom_Cliente_Est 
         Height          =   285
         Left            =   840
         TabIndex        =   33
         Top             =   1080
         Width           =   3600
      End
      Begin VB.TextBox TxtCod_Cliente_Est 
         Height          =   285
         Left            =   120
         TabIndex        =   32
         Top             =   1080
         Width           =   675
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Estilo Cliente"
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
         Left            =   600
         TabIndex        =   39
         Top             =   240
         Width           =   1125
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Temporada"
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
         Left            =   120
         TabIndex        =   37
         Top             =   1440
         Width           =   960
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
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
         Left            =   120
         TabIndex        =   34
         Top             =   840
         Width           =   600
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Opciones"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2655
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   2175
      Begin VB.OptionButton optFechaCancelacion 
         Caption         =   "Fecha de Cancelación"
         Height          =   330
         Left            =   240
         TabIndex        =   46
         Top             =   2040
         Width           =   1815
      End
      Begin VB.OptionButton OptEstCli 
         Caption         =   "Estilo Cliente"
         Height          =   330
         Left            =   240
         TabIndex        =   30
         Top             =   1680
         Width           =   1815
      End
      Begin VB.OptionButton OptRelacion 
         Caption         =   "Relacion de Pedidos"
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   1320
         Width           =   1815
      End
      Begin VB.OptionButton OptCliente 
         Caption         =   "Por Cliente"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   960
         Width           =   1815
      End
      Begin VB.OptionButton OptNP 
         Caption         =   "Por OP"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   630
         Width           =   855
      End
      Begin VB.OptionButton OptFechas 
         Caption         =   "Fecha de Despacho"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   300
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.Label Label15 
         Caption         =   "Fecha de Cancelación"
         Height          =   135
         Left            =   480
         TabIndex        =   47
         Top             =   2160
         Width           =   1455
      End
      Begin VB.Label Label16 
         Caption         =   "Label16"
         Height          =   15
         Left            =   600
         TabIndex        =   45
         Top             =   2160
         Width           =   1335
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3000
      TabIndex        =   5
      Top             =   2760
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmCCReportexDespacho.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame FraRelacion 
      Caption         =   "Relacion Pedidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1425
      Left            =   2280
      TabIndex        =   22
      Top             =   960
      Visible         =   0   'False
      Width           =   4545
      Begin VB.ListBox lstOps 
         Height          =   840
         ItemData        =   "FrmCCReportexDespacho.frx":0090
         Left            =   2280
         List            =   "FrmCCReportexDespacho.frx":0092
         TabIndex        =   24
         Top             =   240
         Width           =   1995
      End
      Begin VB.TextBox TxtNp 
         Height          =   285
         Left            =   480
         TabIndex        =   23
         Top             =   240
         Width           =   990
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "NP"
         Height          =   195
         Left            =   120
         TabIndex        =   27
         Top             =   285
         Width           =   225
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   ">>"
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
         Left            =   1800
         TabIndex        =   26
         Top             =   285
         Width           =   225
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "(Doble Click en Np para sacar de Lista)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   165
         Left            =   1680
         TabIndex        =   25
         Top             =   1155
         Width           =   2670
      End
   End
   Begin VB.Frame FraCliente 
      Height          =   1327
      Left            =   2280
      TabIndex        =   17
      Top             =   720
      Visible         =   0   'False
      Width           =   4575
      Begin MSComCtl2.DTPicker DTPFecMin 
         Height          =   255
         Left            =   2160
         TabIndex        =   28
         Top             =   840
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   450
         _Version        =   393216
         Format          =   55312385
         CurrentDate     =   38358
      End
      Begin VB.TextBox TxtCod_Cliente 
         Height          =   285
         Left            =   120
         TabIndex        =   19
         Top             =   480
         Width           =   675
      End
      Begin VB.TextBox TxtNom_Cliente 
         Height          =   285
         Left            =   840
         TabIndex        =   18
         Top             =   480
         Width           =   3600
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha Minima Despacho "
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   930
         Width           =   1935
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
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
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   600
      End
   End
   Begin VB.Frame FraNP 
      Height          =   975
      Left            =   2280
      TabIndex        =   9
      Top             =   480
      Visible         =   0   'False
      Width           =   4575
      Begin VB.TextBox TxtCod_OrdPro 
         Height          =   285
         Left            =   720
         TabIndex        =   12
         Top             =   615
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1440
         TabIndex        =   11
         Top             =   210
         Width           =   3000
      End
      Begin VB.TextBox TxtCod_Fabrica 
         Height          =   285
         Left            =   720
         TabIndex        =   10
         Top             =   210
         Width           =   705
      End
      Begin VB.Label lblDes_EstPro 
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1560
         TabIndex        =   15
         Top             =   600
         Width           =   3015
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "NP"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   720
         Width           =   225
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   345
         Width           =   525
      End
   End
   Begin VB.Frame FraFechas 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   2280
      TabIndex        =   0
      Top             =   240
      Width           =   4575
      Begin MSComCtl2.DTPicker DTPFec_Ini 
         Height          =   255
         Left            =   1920
         TabIndex        =   1
         Top             =   240
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   450
         _Version        =   393216
         Format          =   55312385
         CurrentDate     =   38266
      End
      Begin MSComCtl2.DTPicker DTPFec_Fin 
         Height          =   255
         Left            =   1920
         TabIndex        =   2
         Top             =   600
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   450
         _Version        =   393216
         Format          =   55312385
         CurrentDate     =   38266
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Final"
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
         Left            =   600
         TabIndex        =   4
         Top             =   670
         Width           =   855
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Inicial"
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
         Left            =   600
         TabIndex        =   3
         Top             =   330
         Width           =   960
      End
   End
End
Attribute VB_Name = "FrmCCReportexDespacho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo, Descripcion, TipoAdd As String
Dim rstAux As New ADODB.Recordset
Dim sOpcion As String
Dim sCod_Cliente As String
Dim sNPs As String

Private Sub Form_Load()
DTPFec_Ini.Value = Date
DTPFec_Fin.Value = Date
DTPFecMin.Value = Date
DTPFecIni.Value = Date
DTPFecFin.Value = Date
End Sub

Private Sub Frame1_DragDrop(Source As Control, x As Single, y As Single)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If OptFechas Then
        sOpcion = 1
    ElseIf OptNP Then
        sOpcion = 2
    ElseIf OptCliente Then
        sOpcion = 3
    ElseIf OptRelacion Then
        Call lst_nps
        sNPs = DevuelveCampo("exec cc_quita_nps_repetidas_de_seleccion '" & sNPs & "'", cCONNECT)
        sOpcion = 4
    ElseIf OptEstCli Then
        sOpcion = 5
        Else
        sOpcion = 6
        
    End If
    
    If sOpcion = "1" Then
        If DTPFec_Ini.Value > DTPFec_Fin.Value Then
            MsgBox "Fecha Inicio debe ser menor a Fecha Fin", vbCritical
            DTPFec_Ini.SetFocus
            Exit Sub
        End If
        If DTPFec_Fin.Value - DTPFec_Ini.Value > 31 Then
            MsgBox "Rango no puede ser mayor a Un mes", vbCritical
            DTPFec_Fin.SetFocus
            Exit Sub
        End If
    End If
    If sOpcion = "6" Then
    If DTPFecIni.Value > DTPFecFin.Value Then
            MsgBox "Fecha Inicio debe ser menor a Fecha Fin", vbCritical
            DTPFec_Ini.SetFocus
            Exit Sub
        End If
     
     If DTPFecFin.Value - DTPFecIni.Value > 31 Then
            MsgBox "Rango no puede ser mayor a Un mes", vbCritical
            DTPFecFin.SetFocus
            Exit Sub
     End If
  
        
    End If
    
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub


Sub Reporte()
Dim oo As Object, lvSql As String
Dim sRuta_Logo As String
Dim sInicio As String
Dim sFin As String

On Error GoTo errReporte
sRuta_Logo = DevuelveCampo("SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
sCod_Cliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente ='" & Trim(TxtCod_Cliente.Text) & "'", cCONNECT)
If sOpcion = "6" Then

strSQL = "cf_muestra_nps_por_rango_Despacho '" & Format(DTPFecIni.Value, "dd/mm/yyyy") & "','" & Format(DTPFecFin.Value, "dd/mm/yyyy") & "','" & _
            sOpcion & "','" & TxtCod_Fabrica.Text & "','" & TxtCod_OrdPro.Text & "','" & sCod_Cliente & "','" & sNPs & "','" & Format(DTPFecMin, "dd/mm/yyyy") & "','" & TxtCodEst_Cli.Text & "'"
Else

strSQL = "cf_muestra_nps_por_rango_Despacho '" & Format(DTPFec_Ini.Value, "dd/mm/yyyy") & "','" & Format(DTPFec_Fin.Value, "dd/mm/yyyy") & "','" & _
            sOpcion & "','" & TxtCod_Fabrica.Text & "','" & TxtCod_OrdPro.Text & "','" & sCod_Cliente & "','" & sNPs & "','" & Format(DTPFecMin, "dd/mm/yyyy") & "','" & TxtCodEst_Cli.Text & "'"
End If

Set oo = CreateObject("excel.application")

If sOpcion = "6" Then
DTPFec_Ini = DTPFecIni.Value
DTPFec_Fin = DTPFecFin.Value

oo.Workbooks.Open vRuta & "\RptSegundasxDespachoCliente.XLT"
Else
oo.Workbooks.Open vRuta & "\RptSegundasxDespacho.XLT"
End If

oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, IIf(OptFechas, Format(DTPFec_Ini.Value, "dd/mm/yyyy"), Format(DTPFecIni.Value, "dd/mm/yyyy")), IIf(OptFechas, Format(DTPFec_Fin.Value, "dd/mm/yyyy"), Format(DTPFecFin.Value, "dd/mm/yyyy")), cCONNECT, Trim(TxtCod_Fabrica.Text), Trim(TxtNom_Fabrica.Text), TxtCod_OrdPro.Text, sOpcion, sCod_Cliente, sNPs, Format(DTPFecMin, "dd/mm/yyyy"), TxtCodEst_Cli, sRuta_Logo
Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub lstOps_DblClick()
lstOps.RemoveItem lstOps.ListIndex
End Sub

Private Sub optcliente_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
     fraCancelacion.Visible = False
ElseIf OptCliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
     fraCancelacion.Visible = False
     TxtCod_Cliente.SetFocus
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
     fraCancelacion.Visible = False
     
ElseIf OptEstCli Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
Else
    FraFechas.Visible = False
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = True
       
End If
End Sub

Private Sub OptEstCli_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
ElseIf OptCliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
ElseIf OptEstCli Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
    fraCancelacion.Visible = False
    TxtCodEst_Cli.SetFocus
    Else
    FraFechas.Visible = False
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = True
End If

End Sub

Private Sub optFechaCancelacion_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False

        
ElseIf OptCliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
        
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = False
        
ElseIf OptEstCli Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
        fraCancelacion.Visible = False
        
    Else
    FraFechas.Visible = False
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = True
End If
    

End Sub

Private Sub OptFechas_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = False
        
ElseIf OptCliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = False
        
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = False
    
    ElseIf OptEstCli Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
        fraCancelacion.Visible = False
        
    Else
    FraFechas.Visible = False
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = True

    
End If
End Sub


Private Sub OptNP_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
     fraCancelacion.Visible = False

ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
    TxtCod_Fabrica.SetFocus
        
ElseIf OptCliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = False
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
        
ElseIf OptEstCli Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
        fraCancelacion.Visible = False
        
Else
   FraFechas.Visible = False
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = True
End If
End Sub

Private Sub OptRelacion_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
     fraCancelacion.Visible = False
       
ElseIf OptCliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
    
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
    fraCancelacion.Visible = False
    TxtNp.SetFocus
    
    
ElseIf OptEstCli Then

    FraNP.Visible = False
    FraFechas.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
        fraCancelacion.Visible = False
    Else
    FraFechas.Visible = False
    FraNP.Visible = False
    FraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
        fraCancelacion.Visible = True
End If
End Sub

Private Sub TxtCod_Cliente_Est_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    TxtCod_Cliente_Est.Text = UCase(TxtCod_Cliente_Est.Text)
    BuscaCliente_Est 1
    Txtcod_TemCli.SetFocus
End If
End Sub

Private Sub TxtCod_Cliente_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    TxtCod_Cliente.Text = UCase(TxtCod_Cliente.Text)
    BUSCACLIENTE 1
    FunctButt1.SetFocus
End If
End Sub

Private Sub TxtCod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    BuscaFabrica 1
    TxtCod_OrdPro.SetFocus
End If
End Sub

Private Sub TxtCod_OrdPro_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    lblDes_EstPro.Tag = ""
    lblDes_EstPro = ""
    
    TxtCod_OrdPro = Format(TxtCod_OrdPro, "00000")
    
    strSQL = "SELECT a.Cod_Fabrica, a.Cod_OrdPro, a.Cod_EstPro, " & _
             "b.Des_EstPro " & _
             "FROM   ES_ORDPRO a, ES_ESTPRO b " & _
             "WHERE  a.Cod_Fabrica = '" & TxtCod_Fabrica & "' " & _
             "AND    a.Cod_OrdPro = '" & TxtCod_OrdPro & "' " & _
             "AND    a.Cod_EstPro = b.Cod_EstPro "
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then
        lblDes_EstPro.Tag = !Cod_EstPro
        lblDes_EstPro = !Des_EstPro
        FunctButt1.SetFocus
    End If
    .Close
    End With
    Set rstAux = Nothing
    KeyAscii = 0
End If
End Sub

Private Sub Txtcod_TemCli_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaTemporada(1)
End If
End Sub

Private Sub TxtCodEst_Cli_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt1.SetFocus
    'Call BuscaEstCli(2)
End If
End Sub

Private Sub TxtDes_TemCli_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaTemporada(2)
End If
End Sub

Private Sub TxtNom_Cliente_Est_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaCliente_Est(2)
End If
End Sub

Private Sub TxtNom_Cliente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCACLIENTE(2)
End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    BuscaFabrica 2
    SendKeys "{TAB}"
End If
End Sub

Public Sub BuscaFabrica(Opcion As Integer)
On Error GoTo Fin
Dim iCol As Long
    
    TxtCod_Fabrica = Trim(TxtCod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    strSQL = "SELECT Cod_Fabrica, Nom_Fabrica FROM TG_FABRICA WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & TxtCod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Nom_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    strSQL = strSQL & " ORDER BY Cod_Fabrica"
    
    TxtCod_Fabrica = ""
    TxtNom_Fabrica = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Selccionar Version"
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Cod_Fabrica").Caption = "Version"
        .DGridLista.Columns("Cod_Fabrica").Width = 700
        .DGridLista.Columns("Nom_Fabrica").Caption = "Nombre"
        .DGridLista.Columns("Nom_Fabrica").Width = 5000
        For iCol = 3 To .DGridLista.Columns.Count
            .DGridLista.Columns(iCol).Visible = False
        Next iCol
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Fabrica = Trim(rstAux!Cod_Fabrica)
            TxtNom_Fabrica = Trim(rstAux!Nom_Fabrica)
        End If
    End With
    Codigo = "": Descripcion = ""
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
    "Busca Fabrica (" & Opcion & ")"
End Sub


Public Sub BUSCACLIENTE(Opcion As Integer)
On Error GoTo Fin
Dim iCol As Long
    
    If Opcion = 1 Then
        strSQL = "SELECT Abr_Cliente, Nom_Cliente FROM TG_CLIENTE WHERE ABR_CLIENTE LIKE '%" & Trim(TxtCod_Cliente.Text) & "%' order by abr_cliente"
    Else
        strSQL = "SELECT Abr_Cliente, Nom_Cliente FROM TG_CLIENTE WHERE nom_CLIENTE LIKE '%" & Trim(TxtNom_Cliente.Text) & "%' order by nom_cliente"
    End If
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Cliente"
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Abr_Cliente").Caption = "Cliente"
        .DGridLista.Columns("Nom_Cliente").Caption = "Descripcion"
        .DGridLista.Columns("Abr_Cliente").Width = 750
        .DGridLista.Columns("Nom_Cliente").Width = 5000
        
        If rstAux.RecordCount > 1 Then
            .Show vbModal
        Else
            Codigo = .DGridLista.Value(.DGridLista.Columns("Abr_Cliente").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Nom_Cliente").Index)
        End If
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Cliente = Trim(rstAux!Abr_cliente)
            TxtNom_Cliente = Trim(rstAux!Nom_Cliente)
        End If
    End With
    Codigo = "": Descripcion = ""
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
    "Busca Cliente (" & Opcion & ")"
End Sub


Private Sub TxtNp_GotFocus()
SelectionText TxtNp
End Sub

Private Sub TxtNp_KeyPress(KeyAscii As Integer)
Dim i As Integer
If KeyAscii = vbKeyReturn Then
        If IsNumeric(TxtNp.Text) And Len(RTrim(TxtNp.Text)) > 0 Then
            TxtNp.Text = LPad(TxtNp, 5, "0")
        End If
        
        If Not ExisteCampo("cod_ordpro", "es_ordpro", Trim(TxtNp.Text), cCONNECT) Then
            Aviso "Np Inválida o Inexistente ", 2
            SelectionText TxtNp
            Exit Sub
        Else
'            For i = 0 To lstOps.ListCount - 1
'                lstOps.ListIndex = i
'                sNPs = lstOps.Text
'                If Trim(TxtNp) = sNPs Then
'                    MsgBox "NP ya seleccionada", vbInformation
'                    TxtNp.SetFocus
'                    Exit Sub
'                End If
'            Next
            lstOps.AddItem TxtNp
            TxtNp.Text = ""
            TxtNp.SetFocus
        End If
End If
End Sub

Sub lst_nps()
Dim i As Integer
    If lstOps.ListCount <= 0 Then
        Aviso "Debe seleccionar " & Me.OptRelacion.Caption, 1
        Exit Sub
    End If
     
    sNPs = ""
    For i = 0 To lstOps.ListCount - 1
        lstOps.ListIndex = i
        sNPs = sNPs & lstOps.Text
        If i <> lstOps.ListCount - 1 Then
            sNPs = sNPs & ","
        End If
    Next
End Sub


Public Sub BuscaCliente_Est(Opcion As Integer)
On Error GoTo Fin
Dim iCol As Long
    
    If Opcion = 1 Then
        strSQL = "SELECT Abr_Cliente, Nom_Cliente FROM TG_CLIENTE WHERE ABR_CLIENTE LIKE '%" & Trim(TxtCod_Cliente_Est.Text) & "%' order by abr_cliente"
    Else
        strSQL = "SELECT Abr_Cliente, Nom_Cliente FROM TG_CLIENTE WHERE nom_CLIENTE LIKE '%" & Trim(TxtNom_Cliente_Est.Text) & "%' order by nom_cliente"
    End If
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Cliente"
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Abr_Cliente").Caption = "Cliente"
        .DGridLista.Columns("Nom_Cliente").Caption = "Descripcion"
        .DGridLista.Columns("Abr_Cliente").Width = 750
        .DGridLista.Columns("Nom_Cliente").Width = 5000
        
        If rstAux.RecordCount > 1 Then
            .Show vbModal
        Else
            Codigo = .DGridLista.Value(.DGridLista.Columns("Abr_Cliente").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Nom_Cliente").Index)
        End If
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Cliente_Est = Trim(rstAux!Abr_cliente)
            TxtNom_Cliente_Est = Trim(rstAux!Nom_Cliente)
        End If
    End With
    Codigo = "": Descripcion = ""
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
    "Busca Cliente (" & Opcion & ")"
End Sub

Public Sub BuscaTemporada(Opcion As Integer)
On Error GoTo Fin
Dim iCol As Long

    sCod_Cliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente = '" & TxtCod_Cliente_Est.Text & "'", cCONNECT)
    
    If Opcion = 1 Then
        strSQL = "SELECT cod_temcli as Codigo, nom_TemCli as Descripcion from tg_temcli where cod_cliente ='" & sCod_Cliente & "' and cod_temcli like '%" & Trim(Txtcod_TemCli.Text) & "%' order by cod_temcli"
    Else
        strSQL = "SELECT cod_temcli as Codigo, nom_TemCli as Descripcion from tg_temcli where cod_cliente ='" & sCod_Cliente & "' and nom_temcli like '%" & Trim(TxtDes_TemCli.Text) & "%' order by nom_temcli"
    End If
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Temporada"
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Codigo").Width = 750
        .DGridLista.Columns("Descripcion").Width = 5000
        
        If rstAux.RecordCount > 1 Then
            .Show vbModal
        Else
            Codigo = .DGridLista.Value(.DGridLista.Columns("codigo").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Descripcion").Index)
        End If
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_TemCli = Trim(rstAux!Codigo)
            TxtDes_TemCli = Trim(rstAux!Descripcion)
        End If
    End With
    Codigo = "": Descripcion = ""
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
    "Busca Temporada (" & Opcion & ")"
End Sub


Public Sub BuscaEstCli(Opcion As Integer)
On Error GoTo Fin
Dim iCol As Long

    sCod_Cliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente = '" & TxtCod_Cliente_Est.Text & "'", cCONNECT)
    
    strSQL = "SELECT Cod_EstCli as Codigo, Des_EstCli as Descripcion from tg_estclitem where cod_cliente ='" & sCod_Cliente & "' and cod_temcli = '" & Trim(Txtcod_TemCli.Text) & "' and cod_estcli like '%" & Trim(TxtCodEst_Cli) & "%' order by cod_estcli"
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Estilo Cliente"
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Codigo").Width = 750
        .DGridLista.Columns("Descripcion").Width = 5000
        
        If rstAux.RecordCount > 1 Then
            .Show vbModal
        Else
            Codigo = .DGridLista.Value(.DGridLista.Columns("codigo").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Descripcion").Index)
        End If
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCodEst_Cli = Trim(rstAux!Codigo)
            'TxtDes_TemCli = Trim(rstAux!Descripcion)
        End If
    End With
    Codigo = "": Descripcion = ""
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
    "Busca Estilo Cliente (" & Opcion & ")"
End Sub


