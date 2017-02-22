VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_RegistraIndicadoresProduccion 
   Caption         =   "Registro de Indicadores de Producción"
   ClientHeight    =   8085
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8970
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8085
   ScaleWidth      =   8970
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraItem 
      Height          =   1095
      Left            =   1620
      TabIndex        =   44
      Top             =   0
      Width           =   7320
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2100
         TabIndex        =   46
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox TxtCod_Fabrica 
         Height          =   285
         Left            =   1350
         MaxLength       =   3
         TabIndex        =   45
         Top             =   240
         Width           =   735
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   315
         Left            =   1350
         TabIndex        =   47
         Top             =   615
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "yyyy MMM"
         Format          =   107937795
         CurrentDate     =   37273
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año - Mes :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   270
         TabIndex        =   49
         Top             =   675
         Width           =   990
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fábrica :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   48
         Top             =   285
         Width           =   750
      End
   End
   Begin VB.Frame Frame1 
      Height          =   6885
      Left            =   1620
      TabIndex        =   1
      Top             =   1140
      Width           =   7275
      Begin VB.TextBox txtCalidadHilos 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   6090
         TabIndex        =   50
         Text            =   "0"
         Top             =   4590
         Width           =   855
      End
      Begin VB.TextBox txtValorHilos 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2400
         TabIndex        =   17
         Text            =   "0"
         Top             =   4590
         Width           =   1035
      End
      Begin VB.TextBox txtValorTejeduria 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2400
         TabIndex        =   16
         Text            =   "0"
         Top             =   3900
         Width           =   1035
      End
      Begin VB.TextBox txtProdTintoreria 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2340
         TabIndex        =   15
         Text            =   "0"
         Top             =   630
         Width           =   1065
      End
      Begin VB.TextBox txtProdDespacho 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2370
         TabIndex        =   14
         Text            =   "0"
         Top             =   3150
         Width           =   1065
      End
      Begin VB.TextBox txtProdTelaAcabada 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2340
         TabIndex        =   13
         Text            =   "0"
         Top             =   1830
         Width           =   1065
      End
      Begin VB.TextBox txtProdLavanderia 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2430
         TabIndex        =   12
         Text            =   "0"
         Top             =   6120
         Width           =   1065
      End
      Begin VB.TextBox txtProdAuditoria 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2400
         TabIndex        =   11
         Text            =   "0"
         Top             =   5340
         Width           =   1065
      End
      Begin VB.TextBox txtPorcRepAcabados 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   6060
         TabIndex        =   10
         Text            =   "0"
         Top             =   630
         Width           =   855
      End
      Begin VB.TextBox txtPorcRepTinto 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2550
         TabIndex        =   9
         Text            =   "0"
         Top             =   1050
         Width           =   855
      End
      Begin VB.TextBox txtPorcRepTelaAcabada 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2550
         TabIndex        =   8
         Text            =   "0"
         Top             =   2190
         Width           =   855
      End
      Begin VB.TextBox txtPorcRepLavanderia 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   2640
         TabIndex        =   7
         Text            =   "0"
         Top             =   6450
         Width           =   855
      End
      Begin VB.TextBox txtPorcObsTinto 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   6060
         TabIndex        =   6
         Text            =   "0"
         Top             =   1050
         Width           =   855
      End
      Begin VB.TextBox txtDespachoParcial 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   6090
         TabIndex        =   5
         Text            =   "0"
         Top             =   3150
         Width           =   855
      End
      Begin VB.TextBox txtPorcObsTelaAcabada 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   6060
         TabIndex        =   4
         Text            =   "0"
         Top             =   1830
         Width           =   855
      End
      Begin VB.TextBox txtCalidadLavanderia 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   6120
         TabIndex        =   3
         Text            =   "0"
         Top             =   6120
         Width           =   855
      End
      Begin VB.TextBox txtCalidadTejeduria 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   6090
         TabIndex        =   2
         Text            =   "0"
         Top             =   3900
         Width           =   855
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         Caption         =   "PRODUCCION LAVANDERIA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   55
         Top             =   5760
         Width           =   2100
      End
      Begin VB.Label Label27 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   240
         TabIndex        =   54
         Top             =   6000
         Width           =   6825
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "PRODUCCION AUDITORIA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   53
         Top             =   5010
         Width           =   1980
      End
      Begin VB.Label Label25 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   240
         TabIndex        =   52
         Top             =   5250
         Width           =   6825
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         Caption         =   "% Calidad Hilos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3780
         TabIndex        =   51
         Top             =   4590
         Width           =   1350
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Valorizado Hilos $"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   43
         Top             =   4620
         Width           =   1530
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Valorizado Tejeduría $"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   42
         Top             =   3900
         Width           =   1935
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Prod. Tintorería KG"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   41
         Top             =   660
         Width           =   1650
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "PRODUCCION TINTORERIA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   40
         Top             =   300
         Width           =   2040
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Prod. Despacho KG"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   39
         Top             =   3180
         Width           =   1665
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Prod. Tela Acabada KG"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   3
         Left            =   240
         TabIndex        =   38
         Top             =   1860
         Width           =   1980
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Prod. Lavandería KG"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   5
         Left            =   240
         TabIndex        =   37
         Top             =   6120
         Width           =   1770
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Prod. Auditoría KG"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   6
         Left            =   240
         TabIndex        =   36
         Top             =   5370
         Width           =   1590
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "PRODUCCION TEJEDURIA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   35
         Top             =   3570
         Width           =   1920
      End
      Begin VB.Label Label6 
         Caption         =   "% Reproceso Acabados Tinto"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3720
         TabIndex        =   34
         Top             =   600
         Width           =   2025
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "% Reproceso Tinto"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   33
         Top             =   1050
         Width           =   1620
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "PRODUCCION ACABADOS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   32
         Top             =   1470
         Width           =   1935
      End
      Begin VB.Label Label11 
         Caption         =   "% Reproceso Tela Acabada"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   240
         TabIndex        =   31
         Top             =   2190
         Width           =   2145
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "% Reproceso Lavandería"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   30
         Top             =   6450
         Width           =   2145
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "PRODUCCION DESPACHO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   29
         Top             =   2730
         Width           =   1890
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "% Despachos Parciales"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3780
         TabIndex        =   28
         Top             =   3180
         Width           =   1995
      End
      Begin VB.Label Label14 
         Caption         =   "% Despachos Observados Tinto"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3720
         TabIndex        =   27
         Top             =   1050
         Width           =   2400
      End
      Begin VB.Label Label15 
         Caption         =   "% Observados Tela Acabada(Devoluciones)"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3780
         TabIndex        =   26
         Top             =   1770
         Width           =   2145
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "PRODUCCION HILOS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   25
         Top             =   4260
         Width           =   1545
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "% Calidad Lavandería"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3840
         TabIndex        =   24
         Top             =   6120
         Width           =   1890
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "% Calidad Tejeduría"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3780
         TabIndex        =   23
         Top             =   3930
         Width           =   1755
      End
      Begin VB.Label Label19 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   240
         TabIndex        =   22
         Top             =   3780
         Width           =   6825
      End
      Begin VB.Label Label20 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   240
         TabIndex        =   21
         Top             =   510
         Width           =   6825
      End
      Begin VB.Label Label21 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   240
         TabIndex        =   20
         Top             =   1680
         Width           =   6825
      End
      Begin VB.Label Label22 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   240
         TabIndex        =   19
         Top             =   2970
         Width           =   6825
      End
      Begin VB.Label Label23 
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   240
         TabIndex        =   18
         Top             =   4500
         Width           =   6825
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   4530
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   1560
      _ExtentX        =   2752
      _ExtentY        =   7990
      Custom          =   $"Frm_RegistraIndicadoresProduccion.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1520
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   150
      TabIndex        =   56
      Top             =   4830
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   953
      Custom          =   "0~0~GRABAR~Verdadero~Verdadero~~0~0~4~Grabar~0~Falso~Falso~~Save~1~0~SALIR~Verdadero~Verdadero~~1~0~6~Salir~0~Falso~Falso~~Exit"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RegistraIndicadoresProduccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public Codigo As String
Public Descripcion As String

Private Sub Form_Load()
    Dim sSeguridad  As String

'    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'    Me.FunctButt1.FunctionsUser = sSeguridad

    dtpAnoMes.Value = Date
    Call BuscaFabrica(1)
    Call mostrar
End Sub

Private Sub dtpAnoMes_Change()
    Call Limpiar
    Call mostrar
End Sub

Sub mostrar()
    Dim Rs As New ADODB.Recordset
    
On Error GoTo Fin
    strSQL = "EXEC PRECOTEX_TEXTIL..TX_MUESTRA_INDICADORES_PRODUCCION '" & TxtCod_Fabrica.Text & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "'"
    Set Rs = GetRecordset(cCONNECT, strSQL)
    If Rs.RecordCount > 0 Then
        txtProdTintoreria.Text = Rs!Prod_Tintoreria
        txtProdDespacho.Text = Rs!Prod_Despacho
        txtProdAuditoria.Text = Rs!Prod_Auditoria
        txtProdLavanderia.Text = Rs!Prod_Lavanderia
        txtProdTelaAcabada.Text = Rs!Prod_Acabados
        txtValorTejeduria.Text = Rs!Val_Tejeduria
        txtValorHilos.Text = Rs!Val_Hilos
        txtPorcRepTinto.Text = Rs!Porc_Reproceso_Tinto
        txtPorcRepAcabados.Text = Rs!Porc_Reproceso_Acabados_Tinto
        txtPorcRepLavanderia.Text = Rs!Porc_Reproceso_Lavanderia
        txtPorcRepTelaAcabada.Text = Rs!Porc_Reproceso_Acabados
        txtPorcObsTinto.Text = Rs!Porc_Despacho_Obs_Tinto
        txtDespachoParcial.Text = Rs!Porc_Despacho_Parciales
        txtPorcObsTelaAcabada.Text = Rs!Porc_Despacho_Obs_Acabados
        txtCalidadTejeduria.Text = Rs!Porc_Calidad_Tejeduria
        txtCalidadLavanderia.Text = Rs!Porc_Calidad_Lavanderia
        txtCalidadHilos.Text = Rs!Porc_Calidad_Hilos
    End If
    
    Rs.Close
    Set Rs = Nothing
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Limpiar()
    txtProdTintoreria.Text = "0"
    txtProdDespacho.Text = "0"
    txtProdAuditoria.Text = "0"
    txtProdLavanderia.Text = "0"
    txtProdTelaAcabada.Text = "0"
    txtValorTejeduria.Text = "0"
    txtValorHilos.Text = "0"
    txtPorcRepTinto.Text = "0"
    txtPorcRepAcabados.Text = "0"
    txtPorcRepLavanderia.Text = "0"
    txtPorcRepTelaAcabada.Text = "0"
    txtPorcObsTinto.Text = "0"
    txtDespachoParcial.Text = "0"
    txtPorcObsTelaAcabada.Text = "0"
    txtCalidadTejeduria.Text = "0"
    txtCalidadLavanderia.Text = "0"
    txtCalidadHilos.Text = "0"
End Sub

Private Sub Deshabilitar()
    txtProdTintoreria.Enabled = False
    txtProdDespacho.Enabled = False
    txtProdAuditoria.Enabled = False
    txtProdLavanderia.Enabled = False
    txtProdTelaAcabada.Enabled = False
    txtValorTejeduria.Enabled = False
    txtValorHilos.Enabled = False
    txtPorcRepTinto.Enabled = False
    txtPorcRepAcabados.Enabled = False
    txtPorcRepLavanderia.Enabled = False
    txtPorcRepTelaAcabada.Enabled = False
    txtPorcObsTinto.Enabled = False
    txtDespachoParcial.Enabled = False
    txtPorcObsTelaAcabada.Enabled = False
    txtCalidadTejeduria.Enabled = False
    txtCalidadLavanderia.Enabled = False
    txtCalidadHilos.Enabled = False
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Call Deshabilitar
    
    Select Case ActionName
        Case "TINTORERIA"
            txtProdTintoreria.Enabled = True
            txtPorcRepTinto.Enabled = True
            txtPorcRepAcabados.Enabled = True
            txtPorcObsTinto.Enabled = True
            txtProdTintoreria.SetFocus
            
        Case "ACABADOS"
            txtProdTelaAcabada.Enabled = True
            txtPorcRepTelaAcabada.Enabled = True
            txtPorcObsTelaAcabada.Enabled = True
            txtProdTelaAcabada.SetFocus
            
        Case "DESPACHO"
            txtProdDespacho.Enabled = True
            txtDespachoParcial.Enabled = True
            txtProdDespacho.SetFocus
            
        Case "TEJEDURIA"
            txtValorTejeduria.Enabled = True
            txtCalidadTejeduria.Enabled = True
            txtValorTejeduria.SetFocus
            
        Case "HILOS"
            txtValorHilos.Enabled = True
            txtCalidadHilos.Enabled = True
            txtValorHilos.SetFocus
            
        Case "AUDITORIA"
            txtProdAuditoria.Enabled = True
            txtProdAuditoria.SetFocus
            
        Case "LAVANDERIA"
            txtProdLavanderia.Enabled = True
            txtPorcRepLavanderia.Enabled = True
            txtCalidadLavanderia.Enabled = True
            txtProdLavanderia.SetFocus
    End Select
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            Call GUARDAR_DATOS
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If TxtCod_Fabrica <> "" Then
            dtpAnoMes.SetFocus
        End If
    End If
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    TxtCod_Fabrica = Trim(TxtCod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = TxtCod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & TxtCod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    TxtCod_Fabrica = ""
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
            TxtCod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                TxtCod_Fabrica.Enabled = False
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

Sub GUARDAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim oRs As New ADODB.Recordset
    Dim strSQL As String
    Dim Tipo As String
    
On Error GoTo Guardar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
           
    Con.BeginTrans
    strSQL = "EXEC PRECOTEX_TEXTIL..TX_MAN_INDICADORES_PRODUCCION '" & _
             TxtCod_Fabrica.Text & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "', " & _
             CDbl(txtProdTintoreria.Text) & ", " & CDbl(txtProdDespacho.Text) & ", " & CDbl(txtProdAuditoria.Text) & ", " & CDbl(txtProdLavanderia.Text) & ", " & CDbl(txtProdTelaAcabada.Text) & ", " & _
             CDbl(txtValorTejeduria.Text) & ", " & CDbl(txtValorHilos.Text) & ", " & CDbl(txtPorcRepTinto.Text) & ", " & CDbl(txtPorcRepAcabados.Text) & ", " & CDbl(txtPorcRepLavanderia.Text) & ", " & _
             CDbl(txtPorcRepTelaAcabada.Text) & ", " & CDbl(txtPorcObsTinto.Text) & ", " & CDbl(txtPorcObsTelaAcabada.Text) & ", " & CDbl(txtDespachoParcial.Text) & ", " & _
             CDbl(txtCalidadTejeduria.Text) & ", " & CDbl(txtCalidadLavanderia.Text) & ", " & CDbl(txtCalidadHilos.Text) & ""
            
    Con.Execute strSQL
    Con.CommitTrans
            
    MsgBox "Se grabó correctamente", vbInformation + vbOKOnly, "Sistemas"
            
    Set Con = Nothing
    Exit Sub
Guardar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Guardar_Datos"
End Sub

Private Sub txtDespachoParcial_KeyPress(KeyAscii As Integer)
    SoloNumeros txtDespachoParcial, KeyAscii, True, 4, 2
End Sub

Private Sub txtPorcObsTelaAcabada_KeyPress(KeyAscii As Integer)
    SoloNumeros txtPorcObsTinto, KeyAscii, True, 4, 2
End Sub

Private Sub txtPorcObsTinto_KeyPress(KeyAscii As Integer)
    SoloNumeros txtPorcObsTinto, KeyAscii, True, 4, 2
End Sub

Private Sub txtPorcRepAcabados_KeyPress(KeyAscii As Integer)
    SoloNumeros txtPorcRepAcabados, KeyAscii, True, 4, 2
End Sub

Private Sub txtPorcRepLavanderia_KeyPress(KeyAscii As Integer)
    SoloNumeros txtPorcRepLavanderia, KeyAscii, True, 4, 2
End Sub

Private Sub txtPorcRepTelaAcabada_KeyPress(KeyAscii As Integer)
    SoloNumeros txtPorcRepTelaAcabada, KeyAscii, True, 4, 2
End Sub

Private Sub txtPorcRepTinto_KeyPress(KeyAscii As Integer)
    SoloNumeros txtPorcRepTinto, KeyAscii, True, 4, 2
End Sub

Private Sub txtProdAuditoria_KeyPress(KeyAscii As Integer)
    SoloNumeros txtProdAuditoria, KeyAscii, True, 4, 2
End Sub

Private Sub txtProdDespacho_KeyPress(KeyAscii As Integer)
    SoloNumeros txtProdDespacho, KeyAscii, True, 4, 2
End Sub

Private Sub txtProdLavanderia_KeyPress(KeyAscii As Integer)
    SoloNumeros txtProdLavanderia, KeyAscii, True, 4, 2
End Sub

Private Sub txtProdTelaAcabada_KeyPress(KeyAscii As Integer)
    SoloNumeros txtProdTelaAcabada, KeyAscii, True, 4, 2
End Sub

Private Sub txtProdTintoreria_KeyPress(KeyAscii As Integer)
    SoloNumeros txtProdTintoreria, KeyAscii, True, 4, 2
End Sub

Private Sub txtValorHilos_KeyPress(KeyAscii As Integer)
    SoloNumeros txtValorHilos, KeyAscii, True, 4, 2
End Sub

Private Sub txtValorTejeduria_KeyPress(KeyAscii As Integer)
    SoloNumeros txtValorTejeduria, KeyAscii, True, 4, 2
End Sub

Private Sub txtCalidadTejeduria_KeyPress(KeyAscii As Integer)
    SoloNumeros txtCalidadTejeduria, KeyAscii, True, 4, 2
End Sub

Private Sub txtCalidadHilos_KeyPress(KeyAscii As Integer)
    SoloNumeros txtCalidadHilos, KeyAscii, True, 4, 2
End Sub

Private Sub txtCalidadLavanderia_KeyPress(KeyAscii As Integer)
    SoloNumeros txtCalidadLavanderia, KeyAscii, True, 4, 2
End Sub
