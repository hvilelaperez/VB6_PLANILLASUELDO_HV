VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form FrmManCentro_Costo 
   Caption         =   "Mantenimiento Centro de Costos"
   ClientHeight    =   10665
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10080
   LinkTopic       =   "Form1"
   ScaleHeight     =   10665
   ScaleWidth      =   10080
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Txt_Concepto 
      Height          =   285
      Left            =   1800
      MaxLength       =   16
      TabIndex        =   2
      Top             =   4680
      Width           =   2145
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   10095
      Begin VB.TextBox txtdato 
         Height          =   285
         Left            =   6240
         TabIndex        =   58
         Top             =   360
         Width           =   2145
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   840
         MaxLength       =   3
         TabIndex        =   0
         Top             =   360
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   1560
         TabIndex        =   14
         Top             =   360
         Width           =   3345
      End
      Begin VB.CommandButton Cmd_Buscar 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   8640
         TabIndex        =   6
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   5280
         TabIndex        =   59
         Top             =   360
         Width           =   885
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   360
         Width           =   570
      End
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
      Height          =   5400
      Left            =   0
      TabIndex        =   8
      Top             =   4440
      Width           =   10065
      Begin VB.TextBox TXTCCGERENCIAL 
         Height          =   285
         Left            =   2520
         TabIndex        =   56
         Top             =   4850
         Width           =   3855
      End
      Begin VB.TextBox txtasegcorte 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2040
         TabIndex        =   52
         Text            =   "0"
         Top             =   4440
         Width           =   735
      End
      Begin VB.TextBox txtasegcostura 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4920
         TabIndex        =   51
         Text            =   "0"
         Top             =   4440
         Width           =   735
      End
      Begin VB.TextBox txtasegacabado 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   7920
         TabIndex        =   50
         Text            =   "0"
         Top             =   4440
         Width           =   735
      End
      Begin VB.CheckBox chkflg_indirecto_distribuible 
         Caption         =   "Indirecto Distribuible"
         Height          =   255
         Left            =   240
         TabIndex        =   49
         Top             =   4080
         Width           =   1815
      End
      Begin VB.CheckBox chkflg_PROD_iNTERNA 
         Caption         =   "Sólo afecta a Producción Interna"
         Height          =   255
         Left            =   2400
         TabIndex        =   48
         Top             =   4080
         Width           =   2775
      End
      Begin VB.TextBox txtsector 
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   45
         Top             =   3600
         Width           =   708
      End
      Begin VB.TextBox txtdessector 
         Height          =   285
         Left            =   2400
         TabIndex        =   44
         Top             =   3600
         Width           =   2745
      End
      Begin VB.TextBox txtdeslineas 
         Height          =   285
         Left            =   7200
         TabIndex        =   43
         Top             =   3600
         Width           =   2745
      End
      Begin VB.TextBox txtlineas 
         Height          =   285
         Left            =   6480
         MaxLength       =   4
         TabIndex        =   42
         Top             =   3600
         Width           =   708
      End
      Begin VB.TextBox txtDist_Costos_Aseguramiento 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   40
         Text            =   "0"
         Top             =   3120
         Width           =   735
      End
      Begin VB.TextBox txtDist_Costos_Acabado_Externo 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   9000
         TabIndex        =   38
         Text            =   "0"
         Top             =   2760
         Width           =   735
      End
      Begin VB.TextBox txt_Dist_Costos_Costura_Externo 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   5640
         TabIndex        =   36
         Text            =   "0"
         Top             =   2760
         Width           =   735
      End
      Begin VB.TextBox txtDist_Costos_Corte_Externo 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   34
         Text            =   "0"
         Top             =   2760
         Width           =   735
      End
      Begin VB.TextBox txtDist_Costos_Acabado 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   7200
         TabIndex        =   32
         Text            =   "0"
         Top             =   2370
         Width           =   735
      End
      Begin VB.TextBox txtDist_Costos_Costura 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4440
         TabIndex        =   30
         Text            =   "0"
         Top             =   2370
         Width           =   735
      End
      Begin VB.TextBox txtDist_Costos_Corte 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1800
         TabIndex        =   28
         Text            =   "0"
         Top             =   2370
         Width           =   735
      End
      Begin VB.CheckBox Chk_afecto_prima 
         Caption         =   "Afecto Prima"
         Height          =   255
         Left            =   3240
         TabIndex        =   27
         Top             =   2040
         Width           =   1695
      End
      Begin VB.CheckBox Chk_bonificacion 
         Caption         =   "Bonificación"
         Height          =   255
         Left            =   1800
         TabIndex        =   26
         Top             =   2040
         Width           =   1335
      End
      Begin VB.CheckBox Chk_asignado 
         Caption         =   "Asignado"
         Height          =   255
         Left            =   240
         TabIndex        =   25
         Top             =   2040
         Width           =   1455
      End
      Begin VB.TextBox txtquincena_obreros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6720
         TabIndex        =   23
         Text            =   "40"
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox txthoras 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3840
         TabIndex        =   21
         Text            =   "100"
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox txtquincena 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1800
         TabIndex        =   19
         Text            =   "43"
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox txtSufijo 
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   17
         Top             =   1320
         Width           =   708
      End
      Begin VB.TextBox txtdesSufijo 
         Height          =   285
         Left            =   2520
         TabIndex        =   16
         Top             =   1320
         Width           =   3108
      End
      Begin VB.TextBox txtDesprefijo 
         Height          =   285
         Left            =   2520
         TabIndex        =   5
         Top             =   960
         Width           =   3108
      End
      Begin VB.TextBox txtprefijo 
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   4
         Top             =   960
         Width           =   708
      End
      Begin VB.TextBox txtDes_concepto 
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   3
         Top             =   600
         Width           =   3855
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         Caption         =   "Desc. Centro Costo Gerencial"
         Height          =   195
         Left            =   240
         TabIndex        =   57
         Top             =   4905
         Width           =   2100
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "% Aseguramientto Corte"
         Height          =   195
         Left            =   240
         TabIndex        =   55
         Top             =   4470
         Width           =   1680
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "% Aseguramiento Costura"
         Height          =   195
         Left            =   3000
         TabIndex        =   54
         Top             =   4470
         Width           =   1800
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "% Aseguramiento Acabado"
         Height          =   195
         Left            =   5880
         TabIndex        =   53
         Top             =   4470
         Width           =   1905
      End
      Begin VB.Label Label17 
         Caption         =   "Sector Producción"
         Height          =   375
         Left            =   240
         TabIndex        =   47
         Top             =   3480
         Width           =   1215
      End
      Begin VB.Label Label16 
         Caption         =   "Lineas Producción"
         Height          =   375
         Left            =   5520
         TabIndex        =   46
         Top             =   3480
         Width           =   975
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "% Dist. Costos Aseguramiento"
         Height          =   195
         Left            =   240
         TabIndex        =   41
         Top             =   3150
         Width           =   2100
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "% Dist. Costos Acabado Externo"
         Height          =   195
         Left            =   6600
         TabIndex        =   39
         Top             =   2790
         Width           =   2280
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "% Dist. Costos Costura Externo"
         Height          =   195
         Left            =   3360
         TabIndex        =   37
         Top             =   2790
         Width           =   2175
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "% Dist. Costos Corte Externo"
         Height          =   195
         Left            =   240
         TabIndex        =   35
         Top             =   2790
         Width           =   2010
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "% Dist. Costos Acabado"
         Height          =   195
         Left            =   5400
         TabIndex        =   33
         Top             =   2400
         Width           =   1695
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "% Dist. Costos Costura"
         Height          =   195
         Left            =   2760
         TabIndex        =   31
         Top             =   2400
         Width           =   1590
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "% Dist. Costos Corte"
         Height          =   195
         Left            =   240
         TabIndex        =   29
         Top             =   2400
         Width           =   1425
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "% Quincena Obreros"
         Height          =   195
         Left            =   5160
         TabIndex        =   24
         Top             =   1725
         Width           =   1455
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "% Horas"
         Height          =   195
         Left            =   3120
         TabIndex        =   22
         Top             =   1725
         Width           =   585
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "% Quincena"
         Height          =   195
         Left            =   240
         TabIndex        =   20
         Top             =   1725
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Sufijo Contable"
         Height          =   255
         Left            =   240
         TabIndex        =   18
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label6 
         Caption         =   "Prefijo Contable"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Lbl_Cuenta 
         Height          =   255
         Left            =   4800
         TabIndex        =   12
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   650
         Width           =   840
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Centro de Costos"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   1215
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
      TabIndex        =   1
      Top             =   960
      Width           =   10080
      Begin GridEX20.GridEX gexLista 
         Height          =   3135
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   5530
         Version         =   "2.0"
         AllowRowSizing  =   -1  'True
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         ContScroll      =   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "FrmManCentro_Costo.frx":0000
         FormatStyle(2)  =   "FrmManCentro_Costo.frx":0138
         FormatStyle(3)  =   "FrmManCentro_Costo.frx":01E8
         FormatStyle(4)  =   "FrmManCentro_Costo.frx":029C
         FormatStyle(5)  =   "FrmManCentro_Costo.frx":0374
         FormatStyle(6)  =   "FrmManCentro_Costo.frx":042C
         FormatStyle(7)  =   "FrmManCentro_Costo.frx":050C
         ImageCount      =   0
         PrinterProperties=   "FrmManCentro_Costo.frx":052C
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   2955
      TabIndex        =   60
      Top             =   9960
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   953
      Custom          =   $"FrmManCentro_Costo.frx":0704
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   4800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmManCentro_Costo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim Stipo As String
Public codigo As String, Descripcion As String
Public scod_fabrica As String, sano As String
Dim sinfo As Integer

Public Sub HABILITA_DATOS()
    If Stipo = "I" Then
        Me.Txt_Concepto.Enabled = True
       
    End If
        Me.txtDes_concepto.Enabled = True
        Me.txtprefijo.Enabled = True
        Me.txtDesprefijo.Enabled = True
        Me.txtSufijo.Enabled = True
        Me.txtdesSufijo.Enabled = True
        Me.txtquincena.Enabled = True
        Me.txthoras.Enabled = True
        Me.txtquincena_obreros.Enabled = True
        
        Me.Chk_asignado.Enabled = True
        Me.Chk_bonificacion.Enabled = True
        Me.Chk_afecto_prima.Enabled = True
        Me.txtDist_Costos_Corte.Enabled = True
        Me.txtDist_Costos_Costura.Enabled = True
        Me.txtDist_Costos_Acabado.Enabled = True
        Me.txtDist_Costos_Corte_Externo.Enabled = True
        
        Me.txt_Dist_Costos_Costura_Externo.Enabled = True
        Me.txtDist_Costos_Acabado_Externo.Enabled = True
        Me.txtDist_Costos_Aseguramiento.Enabled = True
        Me.txtsector.Enabled = True
        Me.txtdessector.Enabled = True
        Me.txtlineas.Enabled = True
        Me.txtdeslineas.Enabled = True
        
        Me.chkflg_indirecto_distribuible.Enabled = True
        Me.chkflg_PROD_iNTERNA.Enabled = True
        Me.txtasegcorte.Enabled = True
        Me.txtasegcostura.Enabled = True
        Me.txtasegacabado.Enabled = True
        Me.TXTCCGERENCIAL.Enabled = True
        
End Sub

Public Sub INHABILITA_DATOS()

        Me.Txt_Concepto.Enabled = False
        Me.txtDes_concepto.Enabled = False

        Me.txtprefijo.Enabled = False
        Me.txtDesprefijo.Enabled = False
        Me.txtSufijo.Enabled = False
        Me.txtdesSufijo.Enabled = False
        Me.txtquincena.Enabled = False
        Me.txthoras.Enabled = False
        Me.txtquincena_obreros.Enabled = False
        
        Me.Chk_asignado.Enabled = False
        Me.Chk_bonificacion.Enabled = False
        Me.Chk_afecto_prima.Enabled = False
        Me.txtDist_Costos_Corte.Enabled = False
        Me.txtDist_Costos_Costura.Enabled = False
        Me.txtDist_Costos_Acabado.Enabled = False
        Me.txtDist_Costos_Corte_Externo.Enabled = False
        
        Me.txt_Dist_Costos_Costura_Externo.Enabled = False
        Me.txtDist_Costos_Acabado_Externo.Enabled = False
        Me.txtDist_Costos_Aseguramiento.Enabled = False
        Me.txtsector.Enabled = False
        Me.txtdessector.Enabled = False
        Me.txtlineas.Enabled = False
        Me.txtdeslineas.Enabled = False
        
        Me.chkflg_indirecto_distribuible.Enabled = False
        Me.chkflg_PROD_iNTERNA.Enabled = False
        Me.txtasegcorte.Enabled = False
        Me.txtasegcostura.Enabled = False
        Me.txtasegacabado.Enabled = False
        Me.TXTCCGERENCIAL.Enabled = False
'
       
End Sub

Sub CARGA_GRID()

    Strsql = "EXEC UP_MAN_CENTRO_COSTO 'V','" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(txtdato.Text) & "'"
    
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
Dim SQL As String

    If Me.gexLista.RowCount > 0 Then
    Me.Txt_Concepto.Text = gexLista.Value(gexLista.Columns("Cod_CenCost").Index)
    Me.txtDes_concepto.Text = gexLista.Value(gexLista.Columns("Descripcion").Index)
    Me.txtprefijo.Text = RTrim(gexLista.Value(gexLista.Columns("Prefijo_Contable").Index))
    
    SQL = "SELECT Des_CenCosto FROM CN_CENTROCOSTOS WHERE ANO = '" & sano & "' AND TIP_ORDEN = 'G' AND NIVEL ='2' and Cod_CenCosto='" & RTrim(gexLista.Value(gexLista.Columns("Prefijo_Contable").Index)) & "'"
    Me.txtDesprefijo.Text = Trim(DevuelveCampo(SQL, cCONNECT))
    
    Me.txtSufijo.Text = gexLista.Value(gexLista.Columns("Sufijo_Contable").Index)
    
    SQL = "SELECT Des_CenCosto FROM CN_CENTROCOSTOS WHERE ANO = '" & sano & "' AND TIP_ORDEN = 'D' AND NIVEL ='3' and Cod_CenCosto='" & RTrim(gexLista.Value(gexLista.Columns("Sufijo_Contable").Index)) & "'"
    Me.txtdesSufijo.Text = Trim(DevuelveCampo(SQL, cCONNECT))
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Quincena").Index)) Or Trim(gexLista.Value(gexLista.Columns("Porcentaje_Quincena").Index)) = "" Then
        Me.txtquincena.Text = 0
    Else
        Me.txtquincena.Text = gexLista.Value(gexLista.Columns("Porcentaje_Quincena").Index) * 100
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Horas").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Horas").Index)) = "" Then
        Me.txthoras.Text = 0
    Else
        Me.txthoras.Text = RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Horas").Index)) * 100
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Quincena_Obreros").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Quincena_Obreros").Index)) = "" Then
        Me.txtquincena_obreros.Text = 0
    Else
         Me.txtquincena_obreros.Text = RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Quincena_Obreros").Index)) * 100
    End If
   
    
    If gexLista.Value(gexLista.Columns("Flg_Asignacion").Index) = "S" Then
        Chk_asignado.Value = Checked
    Else
        Chk_asignado.Value = Unchecked
    End If

    If gexLista.Value(gexLista.Columns("Flg_Bonificacion").Index) = "S" Then
        Chk_bonificacion.Value = Checked
    Else
        Chk_bonificacion.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Afecto_Prima").Index) = "S" Then
        Chk_afecto_prima.Value = Checked
    Else
        Chk_afecto_prima.Value = Unchecked
    End If

    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Corte").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Corte").Index)) = "" Then
        Me.txtDist_Costos_Corte.Text = 0
    Else
         Me.txtDist_Costos_Corte.Text = gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Corte").Index)
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Costura").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Costura").Index)) = "" Then
        Me.txtDist_Costos_Costura.Text = 0
    Else
         Me.txtDist_Costos_Costura.Text = gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Costura").Index)
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Acabado").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Acabado").Index)) = "" Then
        Me.txtDist_Costos_Acabado.Text = 0
    Else
         Me.txtDist_Costos_Acabado.Text = RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Acabado").Index))
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Corte_Externo").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Corte_Externo").Index)) = "" Then
        Me.txtDist_Costos_Corte_Externo.Text = 0
    Else
          Me.txtDist_Costos_Corte_Externo.Text = RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Corte_Externo").Index))
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Costura_Externo").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Costura_Externo").Index)) = "" Then
        Me.txt_Dist_Costos_Costura_Externo.Text = 0
    Else
          Me.txt_Dist_Costos_Costura_Externo.Text = gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Costura_Externo").Index)
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Acabado_Externo").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Acabado_Externo").Index)) = "" Then
        Me.txtDist_Costos_Acabado_Externo.Text = 0
    Else
          Me.txtDist_Costos_Acabado_Externo.Text = gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Acabado_Externo").Index)
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Aseguramiento").Index)) Or RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Aseguramiento").Index)) = "" Then
        Me.txtDist_Costos_Aseguramiento.Text = 0
    Else
         Me.txtDist_Costos_Aseguramiento.Text = RTrim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Aseguramiento").Index))
    End If
    
    
    Me.txtsector.Text = RTrim(gexLista.Value(gexLista.Columns("COD_SECTOR").Index))
    
    SQL = "SELECT Des_SecConf from Cf_Sectores_Confeccion WHERE cod_secconf <> '' and Cod_SecConf='" & RTrim(gexLista.Value(gexLista.Columns("COD_SECTOR").Index)) & "'"
    Me.txtdessector.Text = Trim(DevuelveCampo(SQL, cCONNECT))
    
    Me.txtlineas.Text = RTrim(gexLista.Value(gexLista.Columns("COD_LINPRO").Index))
    
    SQL = "SELECT Descripcion from CF_Lineas_Produccion where Cod_SecConf='" & RTrim(gexLista.Value(gexLista.Columns("COD_SECTOR").Index)) & "' and Cod_LinPro='" & RTrim(gexLista.Value(gexLista.Columns("COD_LINPRO").Index)) & "'"
    Me.txtdeslineas.Text = Trim(DevuelveCampo(SQL, cCONNECT))
    
    If gexLista.Value(gexLista.Columns("FLG_INDIRECTOS_DISTRIBUIBLE").Index) = "S" Then
        chkflg_indirecto_distribuible.Value = Checked
    Else
        chkflg_indirecto_distribuible.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("flg_solo_afecta_produccion_interna").Index) = "S" Then
        chkflg_PROD_iNTERNA.Value = Checked
    Else
        chkflg_PROD_iNTERNA.Value = Unchecked
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_CORTE").Index)) Or RTrim(gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_CORTE").Index)) = "" Then
        Me.txtasegcorte.Text = 0
    Else
         Me.txtasegcorte.Text = gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_CORTE").Index)
    End If
    
    If IsNull(gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_COSTURA").Index)) Or RTrim(gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_COSTURA").Index)) = "" Then
        Me.txtasegcostura.Text = 0
    Else
         Me.txtasegcostura.Text = gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_COSTURA").Index)
    End If
    
    
    If IsNull(gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_ACABADO").Index)) Or RTrim(gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_ACABADO").Index)) = "" Then
        Me.txtasegacabado.Text = 0
    Else
         Me.txtasegacabado.Text = RTrim(gexLista.Value(gexLista.Columns("PORC_ASEGURAMIENTO_ACABADO").Index))
    End If
    
    
   
    Me.TXTCCGERENCIAL.Text = RTrim(gexLista.Value(gexLista.Columns("Des_Centro_Costos_Gerencial").Index))
      
    
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
        Me.Txt_Concepto.Text = ""
        Me.txtDes_concepto.Text = ""

        Me.txtprefijo.Text = ""
        Me.txtDesprefijo.Text = ""
        Me.txtSufijo.Text = ""
        Me.txtdesSufijo.Text = ""
        Me.txtquincena.Text = "43"
        Me.txthoras.Text = "100"
        Me.txtquincena_obreros.Text = "40"
        
        Me.Chk_asignado.Enabled = False
        Me.Chk_bonificacion.Enabled = False
        Me.Chk_afecto_prima.Enabled = False
        Me.txtDist_Costos_Corte.Text = "0"
        Me.txtDist_Costos_Costura.Text = "0"
        Me.txtDist_Costos_Acabado.Text = "0"
        Me.txtDist_Costos_Corte_Externo.Text = "0"
        
        Me.txt_Dist_Costos_Costura_Externo.Text = "0"
        Me.txtDist_Costos_Acabado_Externo.Text = "0"
        Me.txtDist_Costos_Aseguramiento.Text = "0"
        Me.txtsector.Text = ""
        Me.txtdessector.Text = ""
        Me.txtlineas.Text = ""
        Me.txtdeslineas.Text = ""
        
        Me.chkflg_indirecto_distribuible.Enabled = False
        Me.chkflg_PROD_iNTERNA.Enabled = False
        Me.txtasegcorte.Text = "0"
        Me.txtasegcostura.Text = "0"
        Me.txtasegacabado.Text = "0"
        Me.TXTCCGERENCIAL.Text = ""
    
    
End Sub

Public Function VALIDA_DATOS() As Boolean
    
'        If txtDes_concepto.Text = "" Then
'            MsgBox "Debe seleccionar una fábrica..."
'            Txtcod_Fabrica.SetFocus
'            Exit Sub
'        End If
'
'        If Txt_Concepto.Text = "" Then
'            MsgBox "Debe seleccionar una fábrica..."
'            Txtcod_Fabrica.SetFocus
'            Exit Sub
'        End If


    
    VALIDA_DATOS = True

End Function

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    
    If Txt_Concepto.Text = "" Or txtDes_concepto.Text = "" Then
        
        MsgBox "Debe ingresar un código y descripcion para el Centro de Costo"
        sinfo = 1
        Exit Sub
    End If
    
    If txtprefijo.Text = "" Or txtSufijo.Text = "" Then
        
        MsgBox "Debe ingresar un Prefijo y Subfijo para el Centro de Costo"
        sinfo = 1
        Exit Sub
    End If

    Con.ConnectionString = cCONNECT
    Con.Open
        Con.BeginTrans
        
        Strsql = "EXEC UP_MAN_CENTRO_COSTO '" & _
        Stipo & "','" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(txtdato.Text) & "','" & Txt_Concepto.Text & _
        "','" & txtDes_concepto.Text & "',0,0,0,0,'" & Date & "', '" & Me.txtprefijo.Text & "','" & Me.txtSufijo.Text & "','" & (Me.txtquincena.Text / 100) & "','" & (Me.txthoras.Text / 100) & "','" & (Me.txtquincena_obreros.Text / 100) & "','" & IIf(Chk_asignado, "S", "N") & _
        "','" & IIf(Chk_bonificacion, "S", "N") & "','" & IIf(Chk_afecto_prima, "S", "N") & "','" & (Me.txtDist_Costos_Corte.Text) & _
        "','" & (Me.txtDist_Costos_Costura.Text) & "','" & (Me.txtDist_Costos_Acabado.Text) & "','" & (Me.txtDist_Costos_Corte_Externo.Text) & "','" & (Me.txt_Dist_Costos_Costura_Externo.Text) & "','" & (Me.txtDist_Costos_Acabado_Externo.Text) & "','" & (Me.txtDist_Costos_Aseguramiento.Text) & "','" & Me.txtsector.Text & "','" & Me.txtlineas.Text & "','" & _
        IIf(Me.chkflg_indirecto_distribuible, "S", "N") & "','" & IIf(Me.chkflg_PROD_iNTERNA, "S", "N") & _
        "','" & (Me.txtasegcorte.Text) & "','" & (Me.txtasegcostura.Text) & "','" & (Me.txtasegacabado.Text) & "','" & Me.TXTCCGERENCIAL.Text & "'"
     
        Con.Execute Strsql
        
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
       
        Strsql = "EXEC UP_MAN_CENTRO_COSTO '" & _
        Stipo & "','" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(txtdato.Text) & "','" & Txt_Concepto.Text & _
        "','" & txtDes_concepto.Text & "',0,0,0,0,'" & Date & "', '" & Me.txtprefijo.Text & "','" & Me.txtSufijo.Text & "','" & (Me.txtquincena.Text / 100) & "','" & (Me.txthoras.Text / 100) & "','" & (Me.txtquincena_obreros.Text / 100) & "','" & IIf(Chk_asignado, "S", "N") & _
        "','" & IIf(Chk_bonificacion, "S", "N") & "','" & IIf(Chk_afecto_prima, "S", "N") & "','" & (Me.txtDist_Costos_Corte.Text) & _
        "','" & (Me.txtDist_Costos_Costura.Text) & "','" & (Me.txtDist_Costos_Acabado.Text) & "','" & (Me.txtDist_Costos_Corte_Externo.Text) & "','" & (Me.txt_Dist_Costos_Costura_Externo.Text) & "','" & (Me.txtDist_Costos_Acabado_Externo.Text) & "','" & (Me.txtDist_Costos_Aseguramiento.Text) & "','" & Me.txtsector.Text & "','" & Me.txtlineas.Text & "','" & _
        IIf(Me.chkflg_indirecto_distribuible, "S", "N") & "','" & IIf(Me.chkflg_PROD_iNTERNA, "S", "N") & _
        "','" & (Me.txtasegcorte.Text) & "','" & (Me.txtasegcostura.Text) & "','" & (Me.txtasegacabado.Text) & "','" & Me.TXTCCGERENCIAL.Text & "'"
     
     
      Con.Execute Strsql
    Con.CommitTrans
    

    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Eliminar_Datos"

End Sub


Private Sub Chk_afecto_prima_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtDist_Costos_Corte.SetFocus
    End If
End Sub

Private Sub Chk_asignado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Chk_bonificacion.SetFocus
    End If
End Sub

Private Sub Chk_bonificacion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Chk_afecto_prima.SetFocus
End If
End Sub

Private Sub chkflg_indirecto_distribuible_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    chkflg_PROD_iNTERNA.SetFocus
End If
End Sub

Private Sub chkflg_PROD_iNTERNA_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtasegcorte.SetFocus
End If
End Sub

Private Sub Cmd_Buscar_Click()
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
sinfo = 0
sano = Year(Date)

    Call INHABILITA_DATOS
'Dim sSeguridad  As String
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'MantFunc1.FunctionsUser = sSeguridad



End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
        If Txtcod_Fabrica.Text = "" Then
            MsgBox "Debe seleccionar una fábrica..."
            Txtcod_Fabrica.SetFocus
            Exit Sub
        End If
            Stipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Txt_Concepto.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
        If Txtcod_Fabrica.Text = "" Then
            MsgBox "Debe seleccionar una fábrica..."
            Txtcod_Fabrica.SetFocus
            Exit Sub
        End If
            Stipo = "U"
            Call HABILITA_DATOS
            Me.txtDes_concepto.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
        If Txtcod_Fabrica.Text = "" Then
            MsgBox "Debe seleccionar una fábrica..."
            Txtcod_Fabrica.SetFocus
            Exit Sub
        End If
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If ELIMINAR = vbYes Then
                Stipo = "D"
                If VALIDA_DATOS Then
                    Call Eliminar_Datos
                    Call CARGA_GRID
                    Stipo = ""
                End If
            End If
        Case "GRABAR"
        If Txtcod_Fabrica.Text = "" Then
            MsgBox "Debe seleccionar una fábrica..."
            Txtcod_Fabrica.SetFocus
            Exit Sub
        End If
            If VALIDA_DATOS Then
                Dim F  As Integer
                       
                F = gexLista.Row
                sinfo = 0
                Call SALVAR_DATOS
                If sinfo = 0 Then
                    Call CARGA_GRID
                    Call INHABILITA_DATOS
                    HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                
                    If Stipo = "U" Then
                        gexLista.Row = F
                        gexLista.SetFocus
                    End If
                    If Stipo = "I" Then
                        gexLista.Row = gexLista.RowCount - 1
                        gexLista.SetFocus
                    End If
                End If
                Stipo = ""
            End If
        Case "DESHACER"
        If Txtcod_Fabrica.Text = "" Then
            MsgBox "Debe seleccionar una fábrica..."
            Txtcod_Fabrica.SetFocus
            Exit Sub
        End If
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            Stipo = ""
         Case "IMPRIMIR"
            Call IMPRIMIR_REPORTE
         Case "SALIR"
            Unload Me
    End Select
End Sub
Private Sub IMPRIMIR_REPORTE()
    On Error GoTo errorimprime
    Dim oo As Object
    Dim adors As ADODB.Recordset
    Dim proSql As String
    Dim sRutaLogo As String
    
    proSql = "EXEC UP_MAN_CENTRO_COSTO 'V','" & Trim(Txtcod_Fabrica.Text) & "','" & Trim(txtdato.Text) & "'"
    Set adors = CargarRecordSetDesconectado(proSql, cCONNECT)
    
    Strsql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(Strsql, cCONNECT)
        
    Set oo = CreateObject("excel.application")
        oo.workbooks.Open App.Path & "\rptManteniCentroCostos.xlt"
        oo.Visible = True
        oo.displayalerts = False
        oo.Run "REPORTE", sRutaLogo, adors
        
    Set oo = Nothing
Exit Sub
errorimprime:
Set oo = Nothing
errores Err.Description
End Sub

Public Sub Configurar_Grid()

   
    Me.gexLista.Columns("Cod_Fabrica").Width = "0"
    Me.gexLista.Columns("Cod_CenCost").Caption = "Concepto"
    Me.gexLista.Columns("Cod_CenCost").Width = "800"
    Me.gexLista.Columns("Descripcion").Caption = "Descripcion"
    Me.gexLista.Columns("Descripcion").Width = "1500"
    Me.gexLista.Columns("Num_Corre").Caption = "NºCorre"
    Me.gexLista.Columns("Num_Corre").Width = "500"
    Me.gexLista.Columns("nivel").Caption = "Nivel"
    Me.gexLista.Columns("nivel").Width = "500"
    Me.gexLista.Columns("Num_Corre_Padre").Caption = "NºCorrePadre"
    Me.gexLista.Columns("Num_Corre_Padre").Width = "500"
    Me.gexLista.Columns("Acceso_Niveles").Caption = "AccesoNiveles"
    Me.gexLista.Columns("Acceso_Niveles").Width = "500"
    Me.gexLista.Columns("Fec_Creacion").Caption = "Fecha"
    Me.gexLista.Columns("Fec_Creacion").Width = "800"
    Me.gexLista.Columns("Prefijo_Contable").Caption = "PrefijoContable"
    Me.gexLista.Columns("Prefijo_Contable").Width = "600"
    Me.gexLista.Columns("Sufijo_Contable").Caption = "SufijoContable"
    Me.gexLista.Columns("Sufijo_Contable").Width = "800"
    Me.gexLista.Columns("Flg_Asignacion").Caption = "Asignacion"
    Me.gexLista.Columns("Flg_Asignacion").Width = "400"
    Me.gexLista.Columns("Porcentaje_Quincena").Caption = "%Quincena"
    Me.gexLista.Columns("Porcentaje_Quincena").Width = "600"
    Me.gexLista.Columns("Porcentaje_Horas").Caption = "%Horas"
    Me.gexLista.Columns("Porcentaje_Horas").Width = "600"
    Me.gexLista.Columns("Porcentaje_Quincena_Obreros").Caption = "%QuincenaObreros"
    Me.gexLista.Columns("Porcentaje_Quincena_Obreros").Width = "600"
    Me.gexLista.Columns("Flg_Bonificacion").Caption = "Bonificacion"
    Me.gexLista.Columns("Flg_Bonificacion").Width = "500"
    Me.gexLista.Columns("Flg_Afecto_Prima").Caption = "AfectoPrima"
    Me.gexLista.Columns("Flg_Afecto_Prima").Width = "500"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Corte").Caption = "%DistCostosCorte"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Corte").Width = "600"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Costura").Caption = "%DistCostosCostura"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Costura").Width = "600"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Acabado").Caption = "%DistCostosAcabado"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Acabado").Width = "600"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Corte_Externo").Caption = "%DistCostosCorteExterno"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Corte_Externo").Width = "600"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Costura_Externo").Caption = "%DistCostosCosturaExterno"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Costura_Externo").Width = "600"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Acabado_Externo").Caption = "%DistCostosAcabadoExterno"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Acabado_Externo").Width = "600"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Aseguramiento").Caption = "%DistCostosAseguramiento"
    Me.gexLista.Columns("Porcentaje_Dist_Costos_Aseguramiento").Width = "600"
    Me.gexLista.Columns("COD_SECTOR").Caption = "Sector"
    Me.gexLista.Columns("COD_SECTOR").Width = "600"
    Me.gexLista.Columns("COD_LINPRO").Caption = "Linea"
    Me.gexLista.Columns("COD_LINPRO").Width = "600"
    Me.gexLista.Columns("FLG_INDIRECTOS_DISTRIBUIBLE").Caption = "Ind.Dist."
    Me.gexLista.Columns("FLG_INDIRECTOS_DISTRIBUIBLE").Width = "600"
    Me.gexLista.Columns("flg_solo_afecta_produccion_interna").Caption = "SoloProd.Interna"
    Me.gexLista.Columns("flg_solo_afecta_produccion_interna").Width = "600"
    Me.gexLista.Columns("PORC_ASEGURAMIENTO_CORTE").Caption = "%Aseg.Corte"
    Me.gexLista.Columns("PORC_ASEGURAMIENTO_CORTE").Width = "600"
    
    Me.gexLista.Columns("PORC_ASEGURAMIENTO_COSTURA").Caption = "%Aseg.Costura"
    Me.gexLista.Columns("PORC_ASEGURAMIENTO_COSTURA").Width = "600"
    Me.gexLista.Columns("PORC_ASEGURAMIENTO_ACABADO").Caption = "%Aseg.Acab."
    Me.gexLista.Columns("PORC_ASEGURAMIENTO_ACABADO").Width = "600"
    Me.gexLista.Columns("Des_Centro_Costos_Gerencial").Caption = "CC.Gerencial"
    Me.gexLista.Columns("Des_Centro_Costos_Gerencial").Width = "800"
    
    
End Sub


Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtDes_concepto.SetFocus
End If
End Sub

Private Sub txt_Dist_Costos_Costura_Externo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txt_Dist_Costos_Costura_Externo.Text) < 0 Or Val(txt_Dist_Costos_Costura_Externo.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtDist_Costos_Acabado_Externo.SetFocus
        End If
    End If
End Sub

Private Sub txtasegacabado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtasegacabado.Text) < 0 Or Val(txtasegacabado.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             TXTCCGERENCIAL.SetFocus
        End If
    End If
End Sub

Private Sub txtasegcorte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtasegcorte.Text) < 0 Or Val(txtasegcorte.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtasegcostura.SetFocus
        End If
    End If
End Sub

Private Sub txtasegcostura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtasegcostura.Text) < 0 Or Val(txtasegcostura.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtasegacabado.SetFocus
        End If
    End If
End Sub

Private Sub TXTCCGERENCIAL_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    MantFunc1.SetFocus
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1

End If
End Sub

Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    Strsql = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
    Case 1: Strsql = Strsql & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: Strsql = Strsql & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = Strsql
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
           txtdato.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub txtdato_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Cmd_Buscar.SetFocus

End If
End Sub

'Private Sub txtCodConceptoRTPS_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        If Trim(Me.txtCodConceptoRTPS.Text) = "" Then
'            Call Me.BuscaConceptoRTPS(3)
'        Else
'            Call Me.BuscaConceptoRTPS(1)
'        End If
'    End If
'End Sub
Private Sub txtDes_concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub
'Private Sub txtDesConceptoRTPS_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'      If Trim(txtDesConceptoRTPS.Text) = "" Then
'        Call Me.BuscaConceptoRTPS(3)
'      Else
'         Call Me.BuscaConceptoRTPS(2)
'      End If
'    End If
'End Sub

Public Sub BuscaPrefijo(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    Strsql = " SELECT Cod_CenCosto AS CODIGO , Des_CenCosto AS DESCRIPCION FROM CN_CENTROCOSTOS WHERE ANO = '" & sano & "'  AND TIP_ORDEN = 'G' AND NIVEL ='2'"
    Me.txtprefijo = Trim(txtprefijo)
    Me.txtDesprefijo = Trim(txtDesprefijo)
    Select Case opcion
    Case 1: Strsql = Strsql & "AND Cod_CenCosto   like '%" & Trim(txtprefijo.Text) & "%'  "
    Case 2: Strsql = Strsql & "AND Des_CenCosto  like '%" & Trim(txtDesprefijo.Text) & "%' "
    Case 3: Strsql = " SELECT RTRIM(Cod_CenCosto) as 'CODIGO' , RTRIM(Des_CenCosto) AS 'DESCRIPCION' FROM CN_CENTROCOSTOS WHERE ANO = '" & sano & "' AND TIP_ORDEN = 'G' AND NIVEL ='2'"
    End Select
    
    
    txtprefijo = ""
    txtDesprefijo = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = Strsql
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        End If
        
        If codigo <> "" Then
            txtprefijo = RTrim(codigo)
            txtDesprefijo = RTrim(Descripcion)
            Me.txtSufijo.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub txtDesprefijo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDesprefijo.Text) = "" Then
        Call Me.BuscaPrefijo(3)
      Else
         Call Me.BuscaPrefijo(2)
      End If
    End If
End Sub


Private Sub txtDist_Costos_Acabado_Externo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtDist_Costos_Acabado_Externo.Text) < 0 Or Val(txtDist_Costos_Acabado_Externo.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtDist_Costos_Aseguramiento.SetFocus
        End If
    End If
End Sub

Private Sub txtDist_Costos_Acabado_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        If Val(txtDist_Costos_Acabado.Text) < 0 Or Val(txtDist_Costos_Acabado.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtDist_Costos_Corte_Externo.SetFocus
        End If
    End If
End Sub

Private Sub txtDist_Costos_Aseguramiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtDist_Costos_Aseguramiento.Text) < 0 Or Val(txtDist_Costos_Aseguramiento.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtsector.SetFocus
        End If
    End If
End Sub

Private Sub txtDist_Costos_Corte_Externo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtDist_Costos_Corte_Externo.Text) < 0 Or Val(txtDist_Costos_Corte_Externo.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txt_Dist_Costos_Costura_Externo.SetFocus
        End If
    End If
End Sub

Private Sub txtDist_Costos_Corte_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        If Val(txtDist_Costos_Corte.Text) < 0 Or Val(txtDist_Costos_Corte.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtDist_Costos_Costura.SetFocus
        End If
    End If
End Sub

Private Sub txtDist_Costos_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtDist_Costos_Costura.Text) < 0 Or Val(txtDist_Costos_Costura.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtDist_Costos_Acabado.SetFocus
        End If
    End If
End Sub

Private Sub txthoras_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txthoras.Text) < 0 Or Val(txthoras.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txtquincena_obreros.SetFocus
        End If
    End If
End Sub

Private Sub txtlineas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtlineas.Text) = "" Then
            Call Me.BuscaLinea(3)
        Else
            Call Me.BuscaLinea(1)
        End If
    End If
End Sub

Private Sub txtprefijo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtprefijo.Text) = "" Then
            Call Me.BuscaPrefijo(3)
        Else
            Call Me.BuscaPrefijo(1)
        End If
    End If
End Sub



Public Sub BuscaSubfijo(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    Strsql = " SELECT Cod_CenCosto AS CODIGO , Des_CenCosto AS DESCRIPCION  FROM CN_CENTROCOSTOS WHERE ANO = '" & sano & "' AND TIP_ORDEN = 'D' AND NIVEL ='3'"
    Me.txtSufijo = Trim(txtSufijo)
    Me.txtdesSufijo = Trim(txtdesSufijo)
    Select Case opcion
    Case 1: Strsql = Strsql & "AND Cod_CenCosto   like '%" & Trim(txtSufijo.Text) & "%'  "
    Case 2: Strsql = Strsql & "AND Des_CenCosto  like '%" & Trim(txtdesSufijo.Text) & "%' "
    Case 3: Strsql = " SELECT RTRIM(Cod_CenCosto) as 'CODIGO' , RTRIM(Des_CenCosto) AS 'DESCRIPCION' FROM CN_CENTROCOSTOS WHERE ANO = '" & sano & "' AND TIP_ORDEN = 'D' AND NIVEL ='3'"
    End Select
    
    
    txtSufijo = ""
    txtdesSufijo = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = Strsql
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        End If
        
        If codigo <> "" Then
            txtSufijo = RTrim(codigo)
            txtdesSufijo = RTrim(Descripcion)
            Me.txtquincena.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub txtdesSufijo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtdesSufijo.Text) = "" Then
        Call Me.BuscaSubfijo(3)
      Else
         Call Me.BuscaSubfijo(2)
      End If
    End If
End Sub

Private Sub txtquincena_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtquincena.Text) < 0 Or Val(txtquincena.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             txthoras.SetFocus
        End If
    End If
End Sub



Private Sub txtquincena_obreros_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtquincena_obreros.Text) < 0 Or Val(txtquincena_obreros.Text) > 100 Then
            MsgBox "El porcetaje tiene que ser entre 0 a 100"
        Else
             Chk_asignado.SetFocus
        End If
    End If

End Sub

Private Sub txtsector_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtsector.Text) = "" Then
            Call Me.BuscaSector(3)
        Else
            Call Me.BuscaSector(1)
        End If
    End If

End Sub

Public Sub BuscaSector(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    Strsql = " SELECT Cod_SecConf AS CODIGO , Des_SecConf AS DESCRIPCION  FROM Cf_Sectores_Confeccion WHERE cod_secconf <> ''"
    Me.txtsector = Trim(txtsector)
    Me.txtdessector = Trim(txtdessector)
    Select Case opcion
    Case 1: Strsql = Strsql & "AND Cod_SecConf   like '%" & Trim(txtsector.Text) & "%'  "
    Case 2: Strsql = Strsql & "AND Des_SecConf  like '%" & Trim(txtdessector.Text) & "%' "
    Case 3: Strsql = " SELECT RTRIM(Cod_SecConf) as 'CODIGO' , RTRIM(Des_SecConf) AS 'DESCRIPCION' FROM Cf_Sectores_Confeccion WHERE  cod_secconf <> ''"
    End Select
    
    
    txtsector = ""
    txtdessector = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = Strsql
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        End If
        
        If codigo <> "" Then
            txtsector = RTrim(codigo)
            txtdessector = RTrim(Descripcion)
            Me.txtlineas.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Public Sub BuscaLinea(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    Strsql = "select cod_linpro as codigo, descripcion from CF_Lineas_Produccion where cod_secconf='" & txtsector.Text & "'"
    Me.txtlineas = Trim(txtlineas)
    Me.txtdeslineas = Trim(txtdeslineas)
    Select Case opcion
    Case 1: Strsql = Strsql & "AND cod_linpro   like '%" & Trim(txtlineas.Text) & "%'  "
    Case 2: Strsql = Strsql & "AND descripcion  like '%" & Trim(txtdeslineas.Text) & "%' "
    Case 3: Strsql = " SELECT RTRIM(cod_linpro) as 'CODIGO' , RTRIM(descripcion) AS 'DESCRIPCION' FROM CF_Lineas_Produccion WHERE cod_secconf='" & txtsector.Text & "'"
    End Select
    
    
    txtlineas = ""
    txtdeslineas = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = Strsql
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        End If
        
        If codigo <> "" Then
            txtlineas = RTrim(codigo)
            txtdeslineas = RTrim(Descripcion)
            Me.chkflg_indirecto_distribuible.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub txtSufijo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtSufijo.Text) = "" Then
            Call Me.BuscaSubfijo(3)
        Else
            Call Me.BuscaSubfijo(1)
        End If
    End If
End Sub




