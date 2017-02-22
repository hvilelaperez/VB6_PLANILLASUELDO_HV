VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form Frm_Show_Retencion_Judicial 
   Caption         =   "Retencion Judicial"
   ClientHeight    =   9990
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11220
   LinkTopic       =   "Form1"
   ScaleHeight     =   9990
   ScaleWidth      =   11220
   StartUpPosition =   3  'Windows Default
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   3600
      TabIndex        =   31
      Top             =   9330
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"Frm_Show_Retencion_Judicial.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Frame Frame2 
      Height          =   5385
      Left            =   0
      TabIndex        =   17
      Top             =   3840
      Width           =   11175
      Begin VB.Frame Frame4 
         Height          =   1665
         Left            =   120
         TabIndex        =   32
         Top             =   3630
         Width           =   10935
         Begin VB.TextBox Txt_CodRetencionGrati 
            Enabled         =   0   'False
            Height          =   285
            Left            =   7650
            TabIndex        =   56
            Top             =   720
            Width           =   855
         End
         Begin VB.TextBox Txt_CodRetencionLiq 
            Enabled         =   0   'False
            Height          =   285
            Left            =   7650
            TabIndex        =   54
            Top             =   1170
            Width           =   855
         End
         Begin VB.TextBox Txt_RetencionLiq 
            Enabled         =   0   'False
            Height          =   285
            Left            =   8490
            TabIndex        =   53
            Top             =   1170
            Width           =   2295
         End
         Begin VB.TextBox Txt_RetencionGrati 
            Enabled         =   0   'False
            Height          =   285
            Left            =   8490
            TabIndex        =   51
            Top             =   720
            Width           =   2295
         End
         Begin VB.TextBox Txt_CodRetencionCts 
            Enabled         =   0   'False
            Height          =   285
            Left            =   7650
            TabIndex        =   49
            Top             =   270
            Width           =   855
         End
         Begin VB.TextBox Txt_RetencionCts 
            Enabled         =   0   'False
            Height          =   285
            Left            =   8490
            TabIndex        =   48
            Top             =   270
            Width           =   2295
         End
         Begin VB.TextBox txtPorLiquidacion 
            Enabled         =   0   'False
            Height          =   285
            Left            =   4860
            TabIndex        =   45
            Top             =   1170
            Width           =   1065
         End
         Begin VB.TextBox txtImpLiquidacion 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2400
            TabIndex        =   44
            Top             =   1170
            Width           =   1065
         End
         Begin VB.TextBox txtPorGratificacion 
            Enabled         =   0   'False
            Height          =   285
            Left            =   4860
            TabIndex        =   41
            Top             =   720
            Width           =   1065
         End
         Begin VB.TextBox txtImpGratificacion 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2400
            TabIndex        =   40
            Top             =   720
            Width           =   1065
         End
         Begin VB.TextBox txtPorCts 
            Enabled         =   0   'False
            Height          =   285
            Left            =   4860
            TabIndex        =   37
            Top             =   270
            Width           =   1065
         End
         Begin VB.TextBox txtImpCts 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2400
            TabIndex        =   36
            Top             =   270
            Width           =   1065
         End
         Begin VB.CheckBox chkLiquidacion 
            Caption         =   "Liquidación"
            Enabled         =   0   'False
            Height          =   255
            Left            =   180
            TabIndex        =   35
            Top             =   1200
            Width           =   1155
         End
         Begin VB.CheckBox chkGratificacion 
            Caption         =   "Gratificación"
            Enabled         =   0   'False
            Height          =   255
            Left            =   180
            TabIndex        =   34
            Top             =   750
            Width           =   1365
         End
         Begin VB.CheckBox chkCts 
            Caption         =   "Cts"
            Enabled         =   0   'False
            Height          =   255
            Left            =   180
            TabIndex        =   33
            Top             =   300
            Width           =   1155
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Retención"
            Height          =   195
            Left            =   6210
            TabIndex        =   55
            Top             =   1230
            Width           =   1095
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Retención"
            Height          =   195
            Left            =   6210
            TabIndex        =   52
            Top             =   780
            Width           =   1095
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Retención"
            Height          =   195
            Left            =   6210
            TabIndex        =   50
            Top             =   330
            Width           =   1095
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Porcentaje"
            Height          =   195
            Left            =   3840
            TabIndex        =   47
            Top             =   1200
            Width           =   765
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Importe"
            Height          =   195
            Left            =   1650
            TabIndex        =   46
            Top             =   1200
            Width           =   525
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Porcentaje"
            Height          =   195
            Left            =   3870
            TabIndex        =   43
            Top             =   750
            Width           =   765
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Importe"
            Height          =   195
            Left            =   1650
            TabIndex        =   42
            Top             =   750
            Width           =   525
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Porcentaje"
            Height          =   195
            Left            =   3870
            TabIndex        =   39
            Top             =   300
            Width           =   765
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Importe"
            Height          =   195
            Left            =   1650
            TabIndex        =   38
            Top             =   300
            Width           =   525
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Datos Retencion"
         Height          =   2505
         Left            =   120
         TabIndex        =   21
         Top             =   1140
         Width           =   10935
         Begin VB.TextBox Txt_Porcentaje 
            Enabled         =   0   'False
            Height          =   285
            Left            =   3630
            TabIndex        =   14
            Top             =   2040
            Width           =   1065
         End
         Begin VB.TextBox Txt_Importe 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1560
            TabIndex        =   13
            Top             =   2040
            Width           =   1065
         End
         Begin VB.TextBox Txt_Retencion 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2400
            TabIndex        =   12
            Top             =   1560
            Width           =   2295
         End
         Begin VB.TextBox Txt_CodRetencion 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1560
            TabIndex        =   11
            Top             =   1560
            Width           =   855
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Activo"
            Height          =   255
            Left            =   5130
            TabIndex        =   15
            Top             =   2100
            Width           =   1335
         End
         Begin VB.TextBox Txt_Cuenta 
            Enabled         =   0   'False
            Height          =   285
            Left            =   6240
            TabIndex        =   25
            Top             =   1170
            Width           =   2415
         End
         Begin VB.TextBox Txt_Banco 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2400
            TabIndex        =   10
            Top             =   1170
            Width           =   2295
         End
         Begin VB.TextBox Txt_CodBanco 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1560
            TabIndex        =   9
            Top             =   1170
            Width           =   855
         End
         Begin VB.TextBox Txt_Nombre 
            Enabled         =   0   'False
            Height          =   300
            Left            =   1560
            TabIndex        =   8
            Top             =   720
            Width           =   3135
         End
         Begin VB.TextBox Txt_Apellido_Materno 
            Enabled         =   0   'False
            Height          =   300
            Left            =   6240
            TabIndex        =   7
            Top             =   360
            Width           =   2415
         End
         Begin VB.TextBox Txt_Apellido_Paterno 
            Enabled         =   0   'False
            Height          =   300
            Left            =   1560
            TabIndex        =   6
            Top             =   360
            Width           =   3135
         End
         Begin VB.Label Label11 
            Caption         =   "Porcentaje"
            Height          =   255
            Left            =   2790
            TabIndex        =   30
            Top             =   2070
            Width           =   975
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Importe"
            Height          =   195
            Left            =   150
            TabIndex        =   29
            Top             =   2070
            Width           =   525
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Retención"
            Height          =   195
            Left            =   120
            TabIndex        =   28
            Top             =   1620
            Width           =   1095
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Nº Cuenta"
            Height          =   195
            Left            =   5280
            TabIndex        =   27
            Top             =   1200
            Width           =   735
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Banco Depósito"
            Height          =   195
            Left            =   120
            TabIndex        =   26
            Top             =   1200
            Width           =   1140
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Nombre"
            Height          =   195
            Left            =   120
            TabIndex        =   24
            Top             =   780
            Width           =   555
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Apellido Materno"
            Height          =   195
            Left            =   4860
            TabIndex        =   23
            Top             =   390
            Width           =   1185
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Apellido Paterno"
            Height          =   195
            Left            =   120
            TabIndex        =   22
            Top             =   360
            Width           =   1155
         End
      End
      Begin VB.Frame Fra_TipoTrabajador 
         Caption         =   "Datos Trabajador"
         Height          =   975
         Left            =   120
         TabIndex        =   18
         Top             =   120
         Width           =   10935
         Begin VB.TextBox TxtTip_Trabajador 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1200
            MaxLength       =   1
            TabIndex        =   3
            Top             =   555
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1680
            MaxLength       =   4
            TabIndex        =   4
            Top             =   555
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Enabled         =   0   'False
            Height          =   285
            Left            =   2520
            TabIndex        =   5
            Top             =   555
            Width           =   3105
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   1
            Top             =   240
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1920
            TabIndex        =   2
            Top             =   240
            Width           =   3705
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            Height          =   195
            Left            =   120
            TabIndex        =   20
            Top             =   540
            Width           =   810
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   225
            Width           =   570
         End
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11175
      Begin GridEX20.GridEX GridEX1 
         Height          =   3495
         Left            =   120
         TabIndex        =   16
         Top             =   240
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   6165
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         ContScroll      =   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Show_Retencion_Judicial.frx":01A6
         Column(2)       =   "Frm_Show_Retencion_Judicial.frx":026E
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Show_Retencion_Judicial.frx":0312
         FormatStyle(2)  =   "Frm_Show_Retencion_Judicial.frx":044A
         FormatStyle(3)  =   "Frm_Show_Retencion_Judicial.frx":04FA
         FormatStyle(4)  =   "Frm_Show_Retencion_Judicial.frx":05AE
         FormatStyle(5)  =   "Frm_Show_Retencion_Judicial.frx":0686
         FormatStyle(6)  =   "Frm_Show_Retencion_Judicial.frx":073E
         ImageCount      =   0
         PrinterProperties=   "Frm_Show_Retencion_Judicial.frx":081E
      End
   End
End
Attribute VB_Name = "Frm_Show_Retencion_Judicial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Scod_Fabrica As String
Public Stip_planilla As String
Public sTipo As String
Public Sec As Integer
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Public Sub CARGA_GRID()

strSQL = "RH_SM_MUESTRA_RETENCION_JUDICIAL  '" & Stip_planilla & "','" & Scod_Fabrica & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.FrozenColumns = 5

SetGeneralGridEX GridEX1, 0, 1

GridEX1.Columns("Cod_fabrica").Width = 0
GridEX1.Columns("Cod_Banco_Deposito").Width = 0
GridEX1.Columns("Cod_Tipo_Retencion").Width = 0
GridEX1.Columns("Sec").Width = 400

GridEX1.Columns("Codigo").Width = 700
GridEX1.Columns("Trabajador").Width = 2400

GridEX1.Columns("Apellido_Paterno").Width = 1200
GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"

GridEX1.Columns("Apellido_Materno").Width = 1200
GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"

GridEX1.Columns("Nombre").Width = 1000
GridEX1.Columns("Nombre").Caption = "Nombres"

GridEX1.Columns("Vigente").Width = 800
GridEX1.Columns("Vigente").Caption = "Vigente"

GridEX1.Columns("Banco").Width = 1500
GridEX1.Columns("Banco").Caption = "Banco"

GridEX1.Columns("Cod_Cuenta_Deposito").Width = 1000
GridEX1.Columns("Cod_Cuenta_Deposito").Caption = "Cuenta"

GridEX1.Columns("Retencion").Width = 1000
GridEX1.Columns("Retencion").Caption = "Retencion"

GridEX1.Columns("Importe").Width = 800
GridEX1.Columns("Importe").Caption = "Importe"

GridEX1.Columns("Porcentaje").Width = 700
GridEX1.Columns("Porcentaje").Caption = "%"

GridEX1.Columns("Cod_Tipo_Retencion_Cts").Width = 0
GridEX1.Columns("Cod_Tipo_Retencion_Gratificacion").Width = 0
GridEX1.Columns("Cod_Tipo_Retencion_Liquidacion").Width = 0
    
End Sub



Public Function SetGeneralGridEX(ByRef GridEx As GridEX20.GridEx, ByVal iFixsCols As Integer, ByVal iTipoColorBack As Integer)

    If iFixsCols > 0 Then
        GridEx.FrozenColumns = iFixsCols
    End If
    
    If iTipoColorBack = 1 Then
        GridEx.BackColor = &H80000018
        GridEx.BackColorBkg = &H80000018
        GridEx.GridLines = jgexGLVertical
        GridEx.GridLineStyle = jgexGLSSmallDots
    Else
        GridEx.BackColor = &H80000005
        GridEx.BackColorBkg = &H80000005
        GridEx.GridLines = jgexGLBoth
        GridEx.GridLineStyle = jgexGLSSmallDots
    End If
    
End Function

Public Sub CARGA_DATOS()
    If Me.GridEX1.RowCount > 0 Then
    
        Txtcod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
        TxtTip_Trabajador = Left(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 1)
        TxtCod_Trabajador = Right(GridEX1.Value(GridEX1.Columns("CODIGO").Index), 4)
        TxtNom_Trabajador = GridEX1.Value(GridEX1.Columns("Trabajador").Index)
        
        Txt_Apellido_Paterno = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
        Txt_Apellido_Materno = GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)
        Txt_Nombre = GridEX1.Value(GridEX1.Columns("Nombre").Index)
        
        Txt_Banco = GridEX1.Value(GridEX1.Columns("Banco").Index)
        Txt_CodBanco = GridEX1.Value(GridEX1.Columns("Cod_Banco_Deposito").Index)
        
        Txt_Cuenta = GridEX1.Value(GridEX1.Columns("Cod_Cuenta_Deposito").Index)
        Txt_CodRetencion = GridEX1.Value(GridEX1.Columns("Cod_Tipo_Retencion").Index)
        Txt_Retencion = GridEX1.Value(GridEX1.Columns("Retencion").Index)
        
        Txt_Importe = GridEX1.Value(GridEX1.Columns("Importe").Index)
        Txt_Porcentaje = GridEX1.Value(GridEX1.Columns("Porcentaje").Index)
        
        If GridEX1.Value(GridEX1.Columns("Vigente").Index) = "S" Then
            Check1.Value = Checked
        Else
            Check1.Value = Unchecked
        End If
        
        If GridEX1.Value(GridEX1.Columns("Flg_Cts").Index) = "S" Then chkCts.Value = 1 Else chkCts.Value = 0
        If GridEX1.Value(GridEX1.Columns("Flg_Gratificacion").Index) = "S" Then chkGratificacion.Value = 1 Else chkGratificacion.Value = 0
        If GridEX1.Value(GridEX1.Columns("Flg_Liquidacion").Index) = "S" Then chkLiquidacion.Value = 1 Else chkLiquidacion.Value = 0
        txtImpCts = GridEX1.Value(GridEX1.Columns("Importe_Cts").Index)
        txtPorCts = GridEX1.Value(GridEX1.Columns("Porcentaje_Cts").Index)
        txtImpGratificacion = GridEX1.Value(GridEX1.Columns("Importe_Gratificacion").Index)
        txtPorGratificacion = GridEX1.Value(GridEX1.Columns("Porcentaje_Gratificacion").Index)
        txtImpLiquidacion = GridEX1.Value(GridEX1.Columns("Importe_Liquidacion").Index)
        txtPorLiquidacion = GridEX1.Value(GridEX1.Columns("Porcentaje_Liquidacion").Index)
        Txt_CodRetencionCts = GridEX1.Value(GridEX1.Columns("Cod_Tipo_Retencion_Cts").Index)
        Txt_CodRetencionGrati = GridEX1.Value(GridEX1.Columns("Cod_Tipo_Retencion_Gratificacion").Index)
        Txt_CodRetencionLiq = GridEX1.Value(GridEX1.Columns("Cod_Tipo_Retencion_Liquidacion").Index)
        Txt_RetencionCts = GridEX1.Value(GridEX1.Columns("RetencionCts").Index)
        Txt_RetencionGrati = GridEX1.Value(GridEX1.Columns("RetencionGrati").Index)
        Txt_RetencionLiq = GridEX1.Value(GridEX1.Columns("RetencionLiq").Index)
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        MantFunc1.SetFocus
    End If
End Sub

Private Sub chkCts_Click()
    If chkCts.Enabled = True And chkCts.Value = 1 Then
        txtImpCts.Enabled = True
        txtPorCts.Enabled = True
    Else
        txtImpCts.Enabled = False
        txtPorCts.Enabled = False
        txtImpCts = "0"
        txtPorCts = "0"
    End If
End Sub

Private Sub chkGratificacion_Click()
    If chkGratificacion.Enabled = True And chkGratificacion.Value = 1 Then
        txtImpGratificacion.Enabled = True
        txtPorGratificacion.Enabled = True
    Else
        txtImpGratificacion.Enabled = False
        txtPorGratificacion.Enabled = False
        txtImpGratificacion = "0"
        txtPorGratificacion = "0"
    End If
End Sub

Private Sub chkLiquidacion_Click()
    If chkLiquidacion.Enabled = True And chkLiquidacion.Value = 1 Then
        txtImpLiquidacion.Enabled = True
        txtPorLiquidacion.Enabled = True
    Else
        txtImpLiquidacion.Enabled = False
        txtPorLiquidacion.Enabled = False
        txtImpLiquidacion = "0"
        txtPorLiquidacion = "0"
    End If
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Public Sub LIMPIA_DATOS()
    TxtTip_Trabajador = ""
    TxtCod_Trabajador = ""
    TxtNom_Trabajador = ""
    Txt_Apellido_Paterno = ""
    Txt_Apellido_Materno = ""
    Txt_Nombre = ""
    Txt_Banco = ""
    Txt_CodBanco = ""
    Txt_Cuenta = ""
    Txt_CodRetencion = ""
    Txt_Retencion = ""
    Txt_Importe = "0"
    Txt_Porcentaje = "0"
    txtImpCts = "0"
    txtPorCts = "0"
    txtImpGratificacion = "0"
    txtPorGratificacion = "0"
    txtImpLiquidacion = "0"
    txtPorLiquidacion = "0"
    chkCts.Value = 0
    chkGratificacion.Value = 0
    chkLiquidacion.Value = 0
    Txt_CodRetencionCts = ""
    Txt_CodRetencionGrati = ""
    Txt_CodRetencionLiq = ""
    Txt_RetencionCts = ""
    Txt_RetencionGrati = ""
    Txt_RetencionLiq = ""
End Sub

Public Sub INHABILITA_DATOS()
    Txtcod_Fabrica.Enabled = False
    
    TxtTip_Trabajador.Enabled = False
    TxtCod_Trabajador.Enabled = False
    TxtNom_Trabajador.Enabled = False
    Txt_Apellido_Paterno.Enabled = False
    Txt_Apellido_Materno.Enabled = False
    Txt_Nombre.Enabled = False
    Txt_Banco.Enabled = False
    Txt_CodBanco.Enabled = False
    Txt_Cuenta.Enabled = False
    Txt_CodRetencion.Enabled = False
    Txt_Retencion.Enabled = False
    Txt_Importe.Enabled = False
    Txt_Porcentaje.Enabled = False
    txtImpCts.Enabled = False
    txtPorCts.Enabled = False
    txtImpGratificacion.Enabled = False
    txtPorGratificacion.Enabled = False
    txtImpLiquidacion.Enabled = False
    txtPorLiquidacion.Enabled = False
    chkCts.Enabled = False
    chkGratificacion.Enabled = False
    chkLiquidacion.Enabled = False
    Txt_CodRetencionCts.Enabled = False
    Txt_CodRetencionGrati.Enabled = False
    Txt_CodRetencionLiq.Enabled = False
End Sub

Public Sub HABILITA_DATOS()
    Txtcod_Fabrica.Enabled = True
    
    TxtTip_Trabajador.Enabled = True
    TxtCod_Trabajador.Enabled = True
    TxtNom_Trabajador.Enabled = True
    Txt_Apellido_Paterno.Enabled = True
    Txt_Apellido_Materno.Enabled = True
    Txt_Nombre.Enabled = True
    Txt_Banco.Enabled = True
    Txt_CodBanco.Enabled = True
    Txt_Cuenta.Enabled = True
    Txt_CodRetencion.Enabled = True
    Txt_Retencion.Enabled = True
    Txt_Importe.Enabled = True
    Txt_Porcentaje.Enabled = True
    txtImpCts.Enabled = True
    txtPorCts.Enabled = True
    txtImpGratificacion.Enabled = True
    txtPorGratificacion.Enabled = True
    txtImpLiquidacion.Enabled = True
    txtPorLiquidacion.Enabled = True
    chkCts.Enabled = True
    chkGratificacion.Enabled = True
    chkLiquidacion.Enabled = True
    Txt_CodRetencionCts.Enabled = True
    Txt_CodRetencionGrati.Enabled = True
    Txt_CodRetencionLiq.Enabled = True
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            
            Sec = 0
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            TxtTip_Trabajador.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Sec = GridEX1.Value(GridEX1.Columns("Sec").Index)
            Call HABILITA_DATOS
            TxtTip_Trabajador.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            chkCts_Click
            chkGratificacion_Click
            chkLiquidacion_Click
        Case "ELIMINAR"
            Sec = GridEX1.Value(GridEX1.Columns("Sec").Index)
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

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
        Con.BeginTrans
        
        strSQL = "EXEC RH_UP_MAN_RETENCION_JUDICAL '" & sTipo & "','" & Stip_planilla & "','" & Scod_Fabrica & _
        "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & Sec & "','" & Txt_Apellido_Paterno & "','" & Txt_Apellido_Materno & _
        "','" & Txt_Nombre & "','" & Txt_CodBanco & "','" & Txt_Cuenta & "','" & IIf(Check1, "S", "N") & "','" & Txt_CodRetencion & "','" & Txt_Importe & "','" & Txt_Porcentaje & _
        "','" & IIf(chkCts, "S", "N") & "','" & txtImpCts & "','" & txtPorCts & "','" & IIf(chkGratificacion, "S", "N") & "','" & txtImpGratificacion & "','" & txtPorGratificacion & _
        "','" & IIf(chkLiquidacion, "S", "N") & "','" & txtImpLiquidacion & "','" & txtPorLiquidacion & "','" & Txt_CodRetencionCts & "','" & Txt_CodRetencionGrati & "','" & Txt_CodRetencionLiq & "'"

        Con.Execute strSQL
        
        Con.CommitTrans
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
End Function

Sub Eliminar_Datos()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
    
       strSQL = "EXEC RH_UP_MAN_RETENCION_JUDICAL '" & sTipo & "','" & Stip_planilla & "','" & Scod_Fabrica & _
        "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & Sec & "','" & Txt_Apellido_Paterno & "','" & Txt_Apellido_Paterno & _
        "','" & Txt_Nombre & "','" & Txt_CodBanco & "','" & Txt_Cuenta & "','" & IIf(Check1, "S", "N") & "','" & Txt_CodRetencion & "','" & Txt_Importe & "','" & Txt_Porcentaje & _
        "','" & IIf(chkCts, "S", "N") & "','" & txtImpCts & "','" & txtPorCts & "','" & IIf(chkGratificacion, "S", "N") & "','" & txtImpGratificacion & "','" & txtPorGratificacion & _
        "','" & IIf(chkLiquidacion, "S", "N") & "','" & txtImpLiquidacion & "','" & txtPorLiquidacion & "','" & Txt_CodRetencionCts & "','" & Txt_CodRetencionGrati & "','" & Txt_CodRetencionLiq & "'"

    Con.Execute strSQL
    Con.CommitTrans

    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Eliminar_Datos"

End Sub

Private Sub Txt_Apellido_Materno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_Nombre.SetFocus
End If

End Sub

Private Sub Txt_Apellido_Paterno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_Apellido_Materno.SetFocus
End If

End Sub

Private Sub Txt_Banco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_banco 2
End If
End Sub

Private Sub Txt_CodBanco_KeyPress(KeyAscii As Integer)
If Txt_CodBanco = "" Then
Busca_banco (3)
End If
If KeyAscii = 13 Then
    Busca_banco (1)
End If
If Txt_CodBanco <> "" Then
    Txt_Cuenta.SetFocus
End If

End Sub


Public Sub Busca_banco(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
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
            Txt_Banco = Trim(rstAux!nom_banco)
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
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Banco (" & Opcion & ")"
End Sub



Private Sub Txt_CodRetencion_KeyPress(KeyAscii As Integer)
If Txt_CodRetencion = "" Then
Busca_Retencion (3)
End If
If KeyAscii = 13 Then
    Busca_Retencion (1)
End If
If Txt_CodRetencion <> "" Then
    Txt_Importe.SetFocus
End If
End Sub

Private Sub Txt_Cuenta_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_CodRetencion.SetFocus
End If
End Sub

Private Sub Txt_Importe_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
Else
    Call SoloNumeros(Txt_Importe, KeyAscii, True, 2)
End If
End Sub

Private Sub Txt_Nombre_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_CodBanco.SetFocus
End If
End Sub

Private Sub Txt_Porcentaje_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
Else
    Call SoloNumeros(Txt_Porcentaje, KeyAscii, True, 3)
End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
End If

End Sub

Private Sub txtImpCts_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtImpCts, KeyAscii, True, 2)
    End If
End Sub

Private Sub txtImpCts_LostFocus()
    If txtImpCts = "" Then txtImpCts = "0"
End Sub

Private Sub txtImpGratificacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtImpGratificacion, KeyAscii, True, 2)
    End If
End Sub

Private Sub txtImpGratificacion_LostFocus()
    If txtImpGratificacion = "" Then txtImpGratificacion = "0"
End Sub

Private Sub txtImpLiquidacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtImpLiquidacion, KeyAscii, True, 2)
    End If
End Sub

Private Sub txtImpLiquidacion_LostFocus()
    If txtImpLiquidacion = "" Then txtImpLiquidacion = "0"
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
    SendKeys "{TAB}"
End If
End Sub

Private Sub txtPorCts_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtPorCts, KeyAscii, True, 2)
    End If
End Sub

Private Sub txtPorCts_LostFocus()
    If txtPorCts = "" Then txtPorCts = "0"
End Sub

Private Sub txtPorGratificacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtPorGratificacion, KeyAscii, True, 2)
    End If
End Sub

Private Sub txtPorGratificacion_LostFocus()
    If txtPorGratificacion = "" Then txtPorGratificacion = "0"
End Sub

Private Sub txtPorLiquidacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtPorLiquidacion, KeyAscii, True, 2)
    End If
End Sub

Private Sub txtPorLiquidacion_LostFocus()
    If txtPorLiquidacion = "" Then txtPorLiquidacion = "0"
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    'Call BUSCATRABAJADOR(1)
    TxtTip_Trabajador = UCase(TxtTip_Trabajador)
    TxtCod_Trabajador.SetFocus
End If
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_fabrica='" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "'"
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

If TxtCod_Trabajador <> "" Then
    Txt_Apellido_Paterno.SetFocus
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Public Sub Busca_Retencion(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
   
    strSQL = "Rh_Muestra_Retencion '" & Opcion & "','" & Txtcod_Fabrica & "','" & Stip_planilla & "','" & Txt_CodRetencion & _
    "','" & Txt_Retencion & "'"
    
    Txt_Retencion = ""
    Txt_CodRetencion = ""
    Txt_CodRetencion.Tag = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Tipo_Retencion").Caption = "Codigo"
        .DGridLista.Columns("Cod_Tipo_Retencion").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Descripcion"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodRetencion = Trim(rstAux!Cod_Tipo_Retencion)
            Txt_CodRetencion.Tag = Trim(rstAux!Cod_Tipo_Retencion)
            Txt_Retencion = Trim(rstAux!Descripcion)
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
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Retencion (" & Opcion & ")"
End Sub

Private Sub Txt_CodRetencionCts_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Txt_CodRetencionCts = "" Then
            Busca_RetencionCts (3)
        Else
            Busca_RetencionCts (1)
        End If
    End If
End Sub

Private Sub Txt_CodRetencionGrati_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Txt_CodRetencionGrati = "" Then
            Busca_RetencionGrati (3)
        Else
            Busca_RetencionGrati (1)
        End If
    End If
End Sub

Private Sub Txt_CodRetencionLiq_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Txt_CodRetencionLiq = "" Then
            Busca_RetencionLiq (3)
        Else
            Busca_RetencionLiq (1)
        End If
    End If
End Sub

Public Sub Busca_RetencionCts(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
   
    strSQL = "Rh_Muestra_Retencion '" & Opcion & "','" & Txtcod_Fabrica & "','" & Stip_planilla & "','" & Txt_CodRetencionCts & _
    "','" & Txt_RetencionCts & "'"
    
    Txt_RetencionCts = ""
    Txt_CodRetencionCts = ""
    Txt_CodRetencionCts.Tag = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Tipo_Retencion").Caption = "Codigo"
        .DGridLista.Columns("Cod_Tipo_Retencion").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Descripcion"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodRetencionCts = Trim(rstAux!Cod_Tipo_Retencion)
            Txt_CodRetencionCts.Tag = Trim(rstAux!Cod_Tipo_Retencion)
            Txt_RetencionCts = Trim(rstAux!Descripcion)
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
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Retencion (" & Opcion & ")"
End Sub

Public Sub Busca_RetencionGrati(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
   
    strSQL = "Rh_Muestra_Retencion '" & Opcion & "','" & Txtcod_Fabrica & "','" & Stip_planilla & "','" & Txt_CodRetencionGrati & _
    "','" & Txt_RetencionGrati & "'"
    
    Txt_RetencionGrati = ""
    Txt_CodRetencionGrati = ""
    Txt_CodRetencionGrati.Tag = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Tipo_Retencion").Caption = "Codigo"
        .DGridLista.Columns("Cod_Tipo_Retencion").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Descripcion"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodRetencionGrati = Trim(rstAux!Cod_Tipo_Retencion)
            Txt_CodRetencionGrati.Tag = Trim(rstAux!Cod_Tipo_Retencion)
            Txt_RetencionGrati = Trim(rstAux!Descripcion)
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
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Retencion (" & Opcion & ")"
End Sub

Public Sub Busca_RetencionLiq(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
   
    strSQL = "Rh_Muestra_Retencion '" & Opcion & "','" & Txtcod_Fabrica & "','" & Stip_planilla & "','" & Txt_CodRetencionLiq & _
    "','" & Txt_RetencionLiq & "'"
    
    Txt_RetencionLiq = ""
    Txt_CodRetencionLiq = ""
    Txt_CodRetencionLiq.Tag = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Tipo_Retencion").Caption = "Codigo"
        .DGridLista.Columns("Cod_Tipo_Retencion").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Descripcion"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodRetencionLiq = Trim(rstAux!Cod_Tipo_Retencion)
            Txt_CodRetencionLiq.Tag = Trim(rstAux!Cod_Tipo_Retencion)
            Txt_RetencionLiq = Trim(rstAux!Descripcion)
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
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Retencion (" & Opcion & ")"
End Sub


