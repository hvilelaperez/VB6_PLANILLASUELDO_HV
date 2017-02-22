VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frm_Show_GenerarPlanilla 
   Caption         =   "Generacion De Planilla"
   ClientHeight    =   5370
   ClientLeft      =   1365
   ClientTop       =   1245
   ClientWidth     =   12555
   LinkTopic       =   "Form1"
   ScaleHeight     =   5370
   ScaleWidth      =   12555
   Begin VB.PictureBox FrmProgramarCorreo 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2250
      Left            =   10200
      ScaleHeight     =   2220
      ScaleWidth      =   5235
      TabIndex        =   19
      Top             =   1740
      Visible         =   0   'False
      Width           =   5265
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2070
         Left            =   -10
         ScaleHeight     =   2040
         ScaleWidth      =   5265
         TabIndex        =   20
         Top             =   -10
         Width           =   5300
         Begin VB.CommandButton CmdCerrarCorreo 
            Caption         =   "&Cerrar"
            Height          =   310
            Left            =   3690
            TabIndex        =   26
            Top             =   1545
            Width           =   1335
         End
         Begin MSComCtl2.DTPicker DpFec_Correo 
            Height          =   315
            Left            =   3600
            TabIndex        =   25
            Top             =   550
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Format          =   135135233
            CurrentDate     =   43384
         End
         Begin VB.CommandButton CmdProgramarCorreo 
            Caption         =   "&Programar"
            Height          =   310
            Left            =   120
            TabIndex        =   21
            Top             =   1560
            Width           =   1335
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "HORA DE ENVIO : 23:00"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000010&
            Height          =   165
            Index           =   3
            Left            =   120
            TabIndex        =   24
            Top             =   960
            Width           =   1845
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   3
            X1              =   0
            X2              =   5880
            Y1              =   270
            Y2              =   270
         End
         Begin VB.Label Lbl1 
            Alignment       =   2  'Center
            Caption         =   "PROGRAMAR ENVIO DE BOLETA POR E-MAIL"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Index           =   5
            Left            =   0
            TabIndex        =   23
            Top             =   55
            Width           =   5250
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "FECHA DE ENVIO DEL CORREO :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   165
            Index           =   4
            Left            =   120
            TabIndex        =   22
            Top             =   600
            Width           =   2415
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   2
            X1              =   0
            X2              =   5280
            Y1              =   1440
            Y2              =   1440
         End
      End
   End
   Begin VB.PictureBox FrmGenerarTelecredito 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2610
      Left            =   2535
      ScaleHeight     =   2580
      ScaleWidth      =   5445
      TabIndex        =   13
      Top             =   1380
      Visible         =   0   'False
      Width           =   5475
      Begin VB.PictureBox Frm1 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2460
         Left            =   -10
         ScaleHeight     =   2430
         ScaleWidth      =   5445
         TabIndex        =   14
         Top             =   -10
         Width           =   5475
         Begin VB.CommandButton CmdGenerarTelecreditoCerrar 
            Caption         =   "&Cerrar"
            Height          =   345
            Left            =   3630
            TabIndex        =   15
            Top             =   1590
            Width           =   1335
         End
         Begin VB.Image ImgInterbank 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   525
            Left            =   210
            MouseIcon       =   "frm_Show_GenerarPlanilla.frx":0000
            MousePointer    =   99  'Custom
            Picture         =   "frm_Show_GenerarPlanilla.frx":030A
            Stretch         =   -1  'True
            ToolTipText     =   "Generar Telecredito >> Interbank <<"
            Top             =   1380
            Width           =   2085
         End
         Begin VB.Image ImgBBVA 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   525
            Left            =   2430
            MouseIcon       =   "frm_Show_GenerarPlanilla.frx":2340
            MousePointer    =   99  'Custom
            Picture         =   "frm_Show_GenerarPlanilla.frx":264A
            Stretch         =   -1  'True
            ToolTipText     =   "Generar Telecredito >> BBVA Continental <<"
            Top             =   780
            Width           =   2085
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "UBICACION : C:\"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000010&
            Height          =   165
            Index           =   2
            Left            =   225
            TabIndex        =   18
            Top             =   2055
            Width           =   1275
         End
         Begin VB.Image ImgScotiabank 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   525
            Left            =   240
            MouseIcon       =   "frm_Show_GenerarPlanilla.frx":3379
            MousePointer    =   99  'Custom
            Picture         =   "frm_Show_GenerarPlanilla.frx":3683
            ToolTipText     =   "Generar Telebanking >> Scotiabank>>"
            Top             =   2250
            Visible         =   0   'False
            Width           =   2070
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   1
            X1              =   0
            X2              =   6900
            Y1              =   2010
            Y2              =   2010
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            Caption         =   "SELECCIONE LA ENTIDAD BANCARIA :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   165
            Index           =   1
            Left            =   195
            TabIndex        =   17
            Top             =   480
            Width           =   2955
         End
         Begin VB.Image ImgBCP 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   495
            Left            =   210
            MouseIcon       =   "frm_Show_GenerarPlanilla.frx":6B5D
            MousePointer    =   99  'Custom
            Picture         =   "frm_Show_GenerarPlanilla.frx":6E67
            ToolTipText     =   "Generar Telecredito >> BCP <<"
            Top             =   780
            Width           =   2070
         End
         Begin VB.Label Lbl1 
            Alignment       =   2  'Center
            Caption         =   "GENERAR PAGO MASIVO"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Index           =   0
            Left            =   210
            TabIndex        =   16
            Top             =   60
            Width           =   5250
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   0
            X1              =   0
            X2              =   6900
            Y1              =   270
            Y2              =   270
         End
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   855
      Left            =   30
      TabIndex        =   3
      Top             =   -60
      Width           =   12495
      Begin VB.CheckBox chkPlanIntegral 
         Caption         =   "Integral"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   8310
         TabIndex        =   27
         Top             =   480
         Width           =   1035
      End
      Begin VB.CommandButton cmdBuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&BUSCAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   11010
         Picture         =   "frm_Show_GenerarPlanilla.frx":A011
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   180
         Width           =   1395
      End
      Begin VB.TextBox Txt_Planilla 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4410
         TabIndex        =   6
         Top             =   420
         Width           =   2175
      End
      Begin VB.TextBox Txt_Tipo 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3900
         TabIndex        =   5
         Top             =   420
         Width           =   495
      End
      Begin VB.TextBox TxtNom_Fabrica 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   855
         TabIndex        =   4
         Top             =   420
         Width           =   2865
      End
      Begin VB.TextBox Txtcod_Fabrica 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         MaxLength       =   3
         TabIndex        =   0
         Top             =   420
         Width           =   705
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   6690
         TabIndex        =   7
         Top             =   420
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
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
         CustomFormat    =   "MMM yyyy"
         Format          =   135135235
         CurrentDate     =   37887
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "TIPO DE PLANILLA"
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
         Left            =   3870
         TabIndex        =   10
         Top             =   240
         Width           =   1470
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "FABRICA"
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
         Left            =   150
         TabIndex        =   9
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "AÑO-MES"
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
         Left            =   6690
         TabIndex        =   8
         Top             =   240
         Width           =   705
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   600
      Left            =   30
      TabIndex        =   2
      Top             =   4740
      Width           =   12435
      _ExtentX        =   21934
      _ExtentY        =   1058
      Custom          =   $"frm_Show_GenerarPlanilla.frx":A113
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1230
      ControlHeigth   =   570
      ControlSeparator=   10
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3375
      Left            =   30
      TabIndex        =   11
      Top             =   810
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   5953
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      UseEvenOddColor =   -1  'True
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frm_Show_GenerarPlanilla.frx":A4DC
      DataMode        =   1
      HeaderFontName  =   "Verdana"
      HeaderFontBold  =   -1  'True
      HeaderFontSize  =   6.75
      HeaderFontWeight=   700
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   270
      ColumnsCount    =   2
      Column(1)       =   "frm_Show_GenerarPlanilla.frx":A82E
      Column(2)       =   "frm_Show_GenerarPlanilla.frx":A8F6
      FormatStylesCount=   8
      FormatStyle(1)  =   "frm_Show_GenerarPlanilla.frx":A99A
      FormatStyle(2)  =   "frm_Show_GenerarPlanilla.frx":AAC2
      FormatStyle(3)  =   "frm_Show_GenerarPlanilla.frx":AB72
      FormatStyle(4)  =   "frm_Show_GenerarPlanilla.frx":AC26
      FormatStyle(5)  =   "frm_Show_GenerarPlanilla.frx":ACFE
      FormatStyle(6)  =   "frm_Show_GenerarPlanilla.frx":ADB6
      FormatStyle(7)  =   "frm_Show_GenerarPlanilla.frx":AE96
      FormatStyle(8)  =   "frm_Show_GenerarPlanilla.frx":B34E
      ImageCount      =   1
      ImagePicture(1) =   "frm_Show_GenerarPlanilla.frx":B79A
      PrinterProperties=   "frm_Show_GenerarPlanilla.frx":BAEC
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   540
      Left            =   30
      TabIndex        =   1
      Top             =   4200
      Width           =   12435
      _ExtentX        =   21934
      _ExtentY        =   953
      Custom          =   $"frm_Show_GenerarPlanilla.frx":BCC4
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1230
      ControlHeigth   =   520
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   12120
      Top             =   4800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frm_Show_GenerarPlanilla"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Dim strSQL As String

Public scod_claseplanilla As String
 
Private Sub CmdBuscar_Click()
    Call mostrar
End Sub

Private Sub CmdCerrarCorreo_Click()
    FrmProgramarCorreo.Visible = False
End Sub

Private Sub CmdGenerarTelecreditoCerrar_Click()
    FrmGenerarTelecredito.Visible = False
    Call mostrar
End Sub

Private Sub Command1_Click()

End Sub

Private Sub CmdProgramarCorreo_Click()
    Call ProgramarCorreo
End Sub

'Private Sub Command1_Click()
'    data_boleta_hialpesa_Empleados
'End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        KeyAscii = 0
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Dim sSeguridad  As String
    
    dtpAnoMes.Value = Date
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    FunctButt2.FunctionsUser = sSeguridad
    
    Dim sSeguridad1  As String
    sSeguridad1 = get_botones1(Me, vper, vemp, Me.Name)
    
    FunctButt3.FunctionsUser = sSeguridad
    
    FrmGenerarTelecredito.Top = 1200
    FrmGenerarTelecredito.Left = 3640
    FrmGenerarTelecredito.Width = 5310
    FrmGenerarTelecredito.Height = 2325
    
    FrmProgramarCorreo.Top = 1200
    FrmProgramarCorreo.Left = 3640
    FrmProgramarCorreo.Width = 5310
    FrmProgramarCorreo.Height = 2070
    
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            If Trim(Txtcod_Fabrica.Text) = "" Then
                MsgBox "Elija una fabrica...!", vbExclamation, Me.Caption
                Txtcod_Fabrica.SetFocus
                Exit Sub
            End If
            
            If Trim(Txt_Tipo.Text) = "" Then
                MsgBox "Elija el tipo de planilla...", vbExclamation, Me.Caption
                Txt_Tipo.SetFocus
                Exit Sub
            End If
            
            With Frm_IngPlanilla
                .sTipo = Txt_Tipo
                .scod_fabrica = Txtcod_Fabrica
                .Saccion = "I"
                strSQL = "SELECT isnull(Flg_Planilla_Semanal,'') FROM Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                If DevuelveCampo(strSQL, cCONNECT) = "S" Then
                    .fraSemana.Visible = True
                    .FraAnomes.Visible = False
                Else
                    .fraSemana.Visible = False
                    .FraAnomes.Visible = True
                End If
                .Show 1
            End With
            
            Call mostrar
            
        Case "DETALLE"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            With Frm_Show_IngConecptos
                .sTipo = Txt_Tipo
                .modo = GridEX1.Value(GridEX1.Columns("ModCalculoTardanza").Index)
                .scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
                .Flg_VacPagParc = DevuelveCampo("SELECT flg_vacaciones_pago_parciales FROM  rh_control", cCONNECT)
                
                If Txt_Tipo = "E" Then
'                    .Frame2.Caption = "Planilla De Empleados"
                    .Caption = "Planilla De Empleados Año-Mes:" & GridEX1.Value(GridEX1.Columns("Ano").Index) & GridEX1.Value(GridEX1.Columns("Mes").Index)
                End If
                
                If Txt_Tipo = "O" Then
'                    .Frame2.Caption = "Planilla De Obreros"
                    .Caption = "Planilla De Obreros Año-Mes:" & GridEX1.Value(GridEX1.Columns("Ano").Index) & GridEX1.Value(GridEX1.Columns("Mes").Index)
                End If
                .Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
                
                If Txt_Tipo = "O" And Txtcod_Fabrica = "001" Then
                    .SanoSemana = GridEX1.Value(GridEX1.Columns("Ano").Index) + GridEX1.Value(GridEX1.Columns("Mes").Index)
                Else
                    .SANO = GridEX1.Value(GridEX1.Columns("Ano").Index)
                    .SMES = GridEX1.Value(GridEX1.Columns("Mes").Index)
                    .SanoSemana = GridEX1.Value(GridEX1.Columns("Ano").Index) + GridEX1.Value(GridEX1.Columns("Mes").Index)
                End If
                .Show 1
            End With
            
        Case "DESCUENTOS"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_DescuentosJudiciales.scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            Frm_DescuentosJudiciales.Stip_planilla = Txt_Tipo
            Frm_DescuentosJudiciales.Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
            Frm_DescuentosJudiciales.mostrar
            Frm_DescuentosJudiciales.Show 1
            
        Case "CALCULO"
            If GridEX1.RowCount = 0 Then Exit Sub
            scod_claseplanilla = Left(GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index), 2)
            Call Generar
            Call mostrar
            
        Case "REVERSION"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call REVERTIR
            Call mostrar
            
        Case "CONSULTAR"
             If GridEX1.RowCount = 0 Then Exit Sub
             Frm_ShowPlanilla_Consulta.Stip_planilla = Txt_Tipo
             Frm_ShowPlanilla_Consulta.TxtTip_Trabajador = Txt_Tipo
             Frm_ShowPlanilla_Consulta.Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
             Frm_ShowPlanilla_Consulta.Txtcod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
             Frm_ShowPlanilla_Consulta.TxtNom_Fabrica = TxtNom_Fabrica.Text
             Frm_ShowPlanilla_Consulta.SANO = GridEX1.Value(GridEX1.Columns("Ano").Index)
             Frm_ShowPlanilla_Consulta.SMES = GridEX1.Value(GridEX1.Columns("Mes").Index)
             Frm_ShowPlanilla_Consulta.fSubsidioS = GridEX1.Value(GridEX1.Columns("Flg_Subsidio_Semanal").Index)
             Frm_ShowPlanilla_Consulta.fSubsidioM = GridEX1.Value(GridEX1.Columns("Flg_Subsidio_Mensual").Index)
             Frm_ShowPlanilla_Consulta.sFlg_Gratificacion = GridEX1.Value(GridEX1.Columns("Flg_Gratificacion").Index)
             
             If GridEX1.Value(GridEX1.Columns("Tip_PLanilla").Index) = "E" Then
                Frm_ShowPlanilla_Consulta.Caption = "Consulta Planilla Empleados : " + GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index)
             Else
                Frm_ShowPlanilla_Consulta.Caption = "Consulta Planilla Obreros :  " + GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index)
             End If
             Frm_ShowPlanilla_Consulta.sOpcion = "1"
             Frm_ShowPlanilla_Consulta.mostrar
             Frm_ShowPlanilla_Consulta.Show 1
        
        Case "TELECREDITO"
             If GridEX1.RowCount = 0 Then Exit Sub
             'If Left(GridEX1.Value(GridEX1.Columns("Status").Index), 1) <> "C" Then
             '   MsgBox "Status De la Planilla No Lo Permite...?", vbQuestion + vbYesNo, sTit
             '   Exit Sub
             'End If
             FrmGenerarTelecredito.Visible = True
            
        
        Case "EXCLUIR"
            If GridEX1.Row = 0 Then Exit Sub
            Frm_ShowSinpago.scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            Frm_ShowSinpago.Stip_planilla = Txt_Tipo
            Frm_ShowSinpago.Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
            Frm_ShowSinpago.fabrica = TxtNom_Fabrica
            
            If GridEX1.Value(GridEX1.Columns("Tip_PLanilla").Index) = "E" Then
                Frm_ShowSinpago.Caption = "Planilla De Empleados :  " + GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index)
            Else
                Frm_ShowSinpago.Caption = "Planilla De Obreros :  " + GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index)
            End If
            
            Frm_ShowSinpago.mostrar
            Frm_ShowSinpago.Show 1
        
        Case "CONSISTENCIA"
            If GridEX1.Row = 0 Then Exit Sub
            
            With Frm_Consistencia_Tareo
                .Stip_planilla = GridEX1.Value(GridEX1.Columns("Tip_PLanilla").Index)
                .scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
                .Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
                .sFabrica = Trim(TxtNom_Fabrica) & " [" & Trim(Txtcod_Fabrica) & "]"
                .sPLANILLA = Trim(Txt_Tipo) & " [" & Trim(Txt_Planilla) & "]"
                .sANO_MES = Trim(GridEX1.Value(GridEX1.Columns("Ano").Index)) & " / " & Trim(GridEX1.Value(GridEX1.Columns("Mes").Index))
                .mostrar
                .Show 1
            End With
            
        Case "VacacionesPendientes"
        
            If GridEX1.Row = 0 Then Exit Sub
            Dim clase As String
            
            clase = Left(GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index), 2)
                
            
            If clase = "09" Then
                With frmVacacionesPendientes
                    .Tip_Planilla = GridEX1.Value(GridEX1.Columns("Tip_PLanilla").Index)
                    .num_corre = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
                    .Show 1
                End With
            End If
                       
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "RETENCION"
            If GridEX1.RowCount = 0 Then Exit Sub
            Frm_Show_Retencion_Judicial.Stip_planilla = Txt_Tipo
            Frm_Show_Retencion_Judicial.Txtcod_Fabrica = Txtcod_Fabrica
            Frm_Show_Retencion_Judicial.TxtNom_Fabrica = TxtNom_Fabrica
            Frm_Show_Retencion_Judicial.scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            Frm_Show_Retencion_Judicial.CARGA_GRID
            Frm_Show_Retencion_Judicial.Show 1
        
        Case "CHEQUE"
            If GridEX1.RowCount = 0 Then Exit Sub
            Reporte
        
        Case "CERRAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            CERRAR_PLANILLA
            mostrar
        
        Case "ACTUAFIJOS"
            If GridEX1.Row = 0 Then Exit Sub
            ActualizarFijos
        
        Case "DATOS"
            If GridEX1.Row = 0 Then Exit Sub
            Frm_Datos_Boleta.scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
            Frm_Datos_Boleta.Stip_planilla = Txt_Tipo
            Frm_Datos_Boleta.Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
            Frm_Datos_Boleta.fabrica = TxtNom_Fabrica

            If GridEX1.Value(GridEX1.Columns("Tip_PLanilla").Index) = "E" Then
                Frm_Datos_Boleta.Caption = "Planilla De Empleados :  " + GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index)
            Else
                Frm_Datos_Boleta.Caption = "Planilla De Obreros :  " + GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index)
            End If

            Frm_Datos_Boleta.mostrar
            Frm_Datos_Boleta.Show 1
            
        Case "Calculotardanza"
        
            If GridEX1.RowCount = 0 Then Exit Sub
            
            If Left(GridEX1.Value(GridEX1.Columns("status").Index), 1) = "P" Then
                FrmModTardanza.codfabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
                FrmModTardanza.tipoplanilla = Txt_Tipo
                FrmModTardanza.numcorre = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
                FrmModTardanza.estado = GridEX1.Value(GridEX1.Columns("status").Index)
                FrmModTardanza.modo = GridEX1.Value(GridEX1.Columns("ModCalculoTardanza").Index)
                FrmModTardanza.importe = GridEX1.Value(GridEX1.Columns("ImporteTardanza").Index)
                FrmModTardanza.Show 1
                
                Call mostrar
            Else
                Call MsgBox("Planilla debe estar planeada", vbInformation, "Mensaje")
            End If
        
        Case "IMPDESCTACTE"
            Call IMPDESCTACTE

        Case "REVCAL"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call RevertirLista
            mostrar
        
        '-->Adicionado Christian Cotaquispe 15-09-2017<--
        Case "REDESSALUD"
            If GridEX1.RowCount = 0 Then Exit Sub
            Dim estado As String
            
            estado = GridEX1.Value(GridEX1.Columns("status").Index)
            'dtpAnoMes
            If Left(estado, 1) <> "L" Then
                MsgBox "Para ejecutar el redondeo de ESSALUD la planilla tiene que estar en el estado L - LISTA", vbOKOnly + vbInformation, "Mensaje"
                Exit Sub
            End If
            
            If MsgBox("Está seguro de ejecutar el proceso de redondeo ESSALUD?", vbYesNo + vbQuestion) = vbYes Then
                pProcesoRedondearESSALUD
            End If
                                
        '--><--
        Case "ENVIOCORREO"
             If GridEX1.RowCount = 0 Then Exit Sub
             If Left(GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index), 2) = "02" Then
                MsgBox "No se programa envio de boletas por adelanto de quincena...", vbInformation, "Mensaje del Sistema"
                Exit Sub
             End If
             
             If Left(GridEX1.Value(GridEX1.Columns("Status").Index), 1) <> "L" Then
                MsgBox "Status De la Planilla No Lo Permite Realizar Dicha Acción...", vbInformation, "Mensaje del Sistema"
                Exit Sub
             End If
             
             FrmProgramarCorreo.Visible = True
             DpFec_Correo.MinDate = Date
             DpFec_Correo.Value = Date
    End Select
End Sub

Private Sub pProcesoRedondearESSALUD()
On Error GoTo err
Dim fabrica As String
Dim Tipo As String
Dim año As String
Dim mes As String
Dim semana As String
Dim nro_planilla As Integer
            
    fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
    Tipo = Txt_Tipo
    año = Trim(GridEX1.Value(GridEX1.Columns("Ano").Index))
    mes = Mid(dtpAnoMes.Value, 4, 2)
    SEMAMA = Trim(GridEX1.Value(GridEX1.Columns("Mes").Index))
    nro_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
    
    'RH_ACTUALIZA_IMPORTE_TRIBUTO_ESSALUD
    ''001','O','2017','08','','35',719,'S'
    '
    'RH_ACTUALIZA_IMPORTE_TRIBUTO_ESSALUD
    ''001','E','2017','08','','',256,'S'
    '?MID(dtpAnoMes.Value,4,2)
    
    strSQL = "RH_ACTUALIZA_IMPORTE_TRIBUTO_ESSALUD '" & fabrica & "','" & Tipo & "','" & año & "','" & mes & "','" & "','" & IIf(Tipo = "E", "", SEMAMA) & "','" & nro_planilla & "','" & S & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    
    MsgBox "El proceso concluyó correctamente", vbOKOnly, "Mensaje"
    Exit Sub
err:
    MsgBox err.Description, vbOKOnly + vbCritical

End Sub

Private Sub RevertirLista()
Dim SQL As String
On Error GoTo hand
    
    sTit = "REVERTIR PLANILLA LISTA DE TRABAJADORES"

    If MsgBox("Desea Revertir Planilla Lista...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
 
    SQL = "RH_REVERSION_PLANILLAS_LISTA '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & _
                                             Txt_Tipo & "','" & _
                                             GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & _
                                             vusu & "','" & _
                                             ComputerName & "'"
        
    Call ExecuteSQL(cCONNECT, SQL)
   
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "REVERTIR PLANILLA LISTA"
End Sub

Private Sub IMPDESCTACTE()
On Error GoTo hand
    Dim rs As ADODB.Recordset
    Dim oo As Object
    Dim Ruta As String
    Dim strSQL As String
    Dim sRutaLogo As String
    
    If Trim(Txt_Tipo) = "" Then
        MsgBox "Ingrese Tipo de Planilla...", vbInformation, Me.Caption
        Txt_Tipo.SetFocus
        Exit Sub
    End If
    
    If GridEX1.RowCount < 1 Then
        MsgBox "No existen registros...", vbInformation, Me.Caption
        Exit Sub
    End If

    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    If GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) <> "" Then
        Set rs = CargarRecordSetDesconectado("EXEC RH_RELACION_DESCUENTOS_CTA_CTE_PERSONAL '" & Trim(Txt_Tipo) & "'," & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "", cCONNECT)
    End If
    
    If rs.BOF And rs.EOF Then
        MsgBox "Ningun Registro...", vbInformation, Me.Caption
        Exit Sub
    End If
    
    rs.MoveFirst
    
    Ruta = vRuta & "\RptDescuentosCtaCtePersonal.xlt"
  
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", rs, "TIPO PLANILLA: " & UCase(Trim(Txt_Tipo)) & " - " & UCase(Trim(Txt_Planilla)), "NRO.PLANILLA: " & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index), sRutaLogo
    Set oo = Nothing

Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub

Sub CERRAR_PLANILLA()

    sTit = "SISTEMA DE PLANILLAS"

    If MsgBox("Desea Cerrar Planilla...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub

    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim SSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
    Con.BeginTrans
    SSQL = "EXEC RH_ACTUALIZA_ALTA_PLANILLA_CALCULADA '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & ComputerName & "','" & vusu & "'"
    Con.Execute SSQL
    Con.CommitTrans

    Aviso "Proceso Culminó Satisfactoriamente", 2
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Sub ActualizarFijos()

    If MsgBox("Esta seguro de actualizar los datos fijo variable ", vbInformation + vbYesNo, "AVISO") = vbYes Then

    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim SSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open

    Con.BeginTrans
    SSQL = "EXEC Rh_Genera_Fijo_Variable '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
    Con.Execute SSQL
    Con.CommitTrans

    Aviso "Proceso Culminó Satisfactoriamente", 2
        
End If

    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GENERAR"
            Call GENERAR_ARCHIVO
    End Select
    
    fraDatos.Visible = False
    GridEX1.Enabled = True
End Sub

Private Sub ImgBCP_Click()
    Call Telecredito
End Sub

Private Sub ImgBBVA_Click()
    Call TelecreditoBBVA
End Sub

Private Sub ImgInterbank_Click()
    Call TelecreditoINTERBANK
End Sub

Private Sub ImgScotiabank_Click()
    Call Telebanking
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        If Txt_Tipo <> "" Then dtpAnoMes.SetFocus
    End If

End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    cmdBuscar.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Sub mostrar()
    Dim strSQL As String
    On Error GoTo Fin
    
    strSQL = "Rh_Muestra_Planilas_Generadas '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & vusu & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & IIf(chkPlanIntegral, "S", "N") & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Dim C As Integer
    
    With GridEX1
        For C = 1 To .Columns.Count
            With .Columns(C)
                .Caption = UCase(.Caption)
                .HeaderAlignment = jgexAlignCenter
                .TextAlignment = jgexAlignCenter
                .Visible = False
            End With
        Next C
        
        '.FrozenColumns = 7
        With .Columns("Ano")
            .Width = 600
            .Caption = "AÑO"
            .Visible = True
        End With
        
        .Columns("Mes").Width = 500
        .Columns("Mes").Visible = True
        
        If Txtcod_Fabrica = "002" Then
            .Columns("Mes").Caption = "MES"
        Else
            .Columns("Mes").Caption = "SEM"
        End If
        
        With .Columns("PLANILLA")
            .Width = 1200
            .Caption = "N°PLANILLA"
            .Visible = True
        End With
        
        With .Columns("Fec_Creacion")
            .Width = 2100
            .Caption = "CREACION"
            .Visible = True
        End With
        
        With .Columns("clase_planilla")
            .Width = 3000
            .Caption = "CLASE"
            .TextAlignment = jgexAlignLeft
            .Visible = True
        End With
        
        With .Columns("Fec_Hora_Inicio_Calculo")
            .Width = 2100
            .Caption = "INICIO CALCULO"
            .Visible = True
        End With
        
        With .Columns("Fec_Hora_Fin_Calculo")
            .Width = 2100
            .Caption = "FIN CALCULO"
            .Visible = True
        End With
        
        With .Columns("Status")
            .Width = 1500
            .Caption = "Status"
            .Visible = True
        End With
        
        .Columns("Status").ColumnType = jgexIconAndText
        .SetFocus
        
    End With
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
    Dim fmtCon  As JSFmtCondition
        
    If RowBuffer.Value(GridEX1.Columns("Clase_Planilla").Index) = "02-Quincena" Then
        RowBuffer.CellStyle(GridEX1.Columns("Status").Index) = "PENDIENTE"
    End If
    
    If RowBuffer.Value(GridEX1.Columns("Clase_Planilla").Index) = "01-Planilla Normal-Fin De Mes" Then
        RowBuffer.CellStyle(GridEX1.Columns("Status").Index) = "EXPLOSIONADO"
    End If
End Sub

Sub Generar()
   Dim SQL As String
   On Error GoTo lblError
    
   sTit = "GENERAR PLANILLA DE TRABAJADORES"
    
   If MsgBox("Desea Generar Planilla...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub

   strSQL = ""
   If Txtcod_Fabrica = "001" Then
        Select Case scod_claseplanilla
            Case "01"
                strSQL = "RH_Calculador_Planilla_Mensual_Cotton '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
            
            Case "02"
                strSQL = "RH_Calculador_Planilla_Quincenal_Cotton '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
            
            Case "03"
                Select Case UCase(Trim(Txt_Tipo.Text))
                     Case "E"
                        strSQL = "EXEC RH_Calculador_GRATIFICACION_General '" & UCase(Trim(Txt_Tipo.Text)) & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
                     Case "O"
                        strSQL = "EXEC RH_Calculador_Planilla_Gratificacion '001','" & UCase(Trim(Txt_Tipo.Text)) & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
                     Case "P"
                        strSQL = "EXEC RH_Calculador_GRATIFICACION_Practicante '" & UCase(Trim(Txt_Tipo.Text)) & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
                
                End Select
            
            Case "04"
                strSQL = "EXEC RH_Calculador_Planilla_General_Cotton '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
            
            Case "09"
               Select Case UCase(Trim(Txt_Tipo.Text))
                      Case "E"
                       'RH_CALCULAdor_PLANILLA_Mensual_Cotton
                        strSQL = "RH_CALCULADOR_PLANILLA_VACACIONES_EMPLEADOS '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
                      Case "O"
                        strSQL = "RH_CALCULADOR_PLANILLA_VACACIONES_OBRERO '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
                      'RH_Calculador_Planilla_General_Cotton
               End Select
            Case "21"
                strSQL = "RH_Calculador_Planilla_Mensual_Practicante '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
            
            Case "22"
                strSQL = "RH_Calculador_Planilla_Integral_Mensual '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
            
            Case "23"
                strSQL = "RH_Calculador_Planilla_Integral_Quincenal '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
                
        End Select
   End If
   
'   If (scod_claseplanilla = "01" Or scod_claseplanilla = "06") And Txtcod_Fabrica = "001" Then
'       SQL = "RH_Calculador_Planilla_Mensual_Cotton '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
'   End If
'
'   If scod_claseplanilla = "02" And Txtcod_Fabrica = "001" Then
'       SQL = "RH_Calculador_Planilla_Quincenal_Cotton '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
'   End If
'
'   If scod_claseplanilla = "04" Or scod_claseplanilla = "05" Then
'       SQL = "RH_Calculador_Planilla_General_Cotton '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
'   End If
'
'   If scod_claseplanilla = "03" And Txtcod_Fabrica = "001" And GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "O" Then
'       SQL = "RH_Calculador_Planilla_Gratificacion '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
'   End If
'
'   If scod_claseplanilla = "03" And Txtcod_Fabrica = "001" And GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" And vemp = "01" Then
'       SQL = "RH_Calculador_Planilla_Gratificacion_Empleados '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
'   End If
'
'   If (scod_claseplanilla = "03" And Txtcod_Fabrica = "002") Or (scod_claseplanilla = "03" And vemp = "03" And GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E") Then
'       SQL = "RH_Calculador_GRATIFICACION_General '" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
'   End If
'
'   If scod_claseplanilla = "06" And (Txtcod_Fabrica = "002" Or (Txtcod_Fabrica = "001" And vemp = "03")) Then
'       SQL = "RH_Calculador_Planilla_General '" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
'   End If
'
'   If scod_claseplanilla = "14" And Txtcod_Fabrica = "002" Then
'       SQL = "RH_Calculador_Planilla_General_ASIGNACION '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
'   End If
   If strSQL <> "" Then
        Call ExecuteSQL(cCONNECT, strSQL)
        MsgBox "Planilla generada satisfactoriamente...", vbInformation, Me.Caption
   Else
        MsgBox "Clase de Planilla no identificada para el calculo automatico......", vbExclamation, Me.Caption
   End If
   
Exit Sub
lblError:
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
    Exit Sub
End Sub

Sub REVERTIR()
Dim SQL As String
On Error GoTo hand
    
   sTit = "REVERTIR PLANILLA DE TRABAJADORES"
    
   If MsgBox("Desea Revertir Planilla...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
 
   SQL = "RH_REVERSION_PLANILLAS_ANO_MES '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
        
   Call ExecuteSQL(cCONNECT, SQL)
   
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "GENERAR PLANILLA"
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If Txtcod_Fabrica <> "" Then
            Txt_Tipo.SetFocus
        End If
    End If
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
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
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

Sub Telecredito()
Dim SQL As String
On Error GoTo hand
    
    If Mid(GridEX1.Value(GridEX1.Columns("Status").Index), 1, 1) = "P" Then
        MsgBox "La planilla esta planeado no se permite generar el telecredito", vbInformation, "Mensaje del sistema"
        Exit Sub
    End If

    sTit = "Generar Telecredito"

    If MsgBox("Desea Generar El Telecredito...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    IMPRIMIR_DOCSALIDA
    
    MsgBox "Archivo generado correctamente...", vbInformation, sTit
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "Telecredito"
End Sub

Sub TelecreditoBBVA()
Dim SQL As String
On Error GoTo hand
    
    If Mid(GridEX1.Value(GridEX1.Columns("Status").Index), 1, 1) = "P" Then
        MsgBox "La planilla esta planeado no se permite generar el Telebanking", vbInformation, "Mensaje del sistema"
        Exit Sub
    End If

    sTit = "Generar Telecredito BBVA Continental"

    If MsgBox("Desea Generar El Telecredito BBVA Continental...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    IMPRIMIR_DOCSALIDA_TELECREDITOBBVA
    
    MsgBox "Archivo generado correctamente...", vbInformation, sTit
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "Telebanking"
End Sub

Sub TelecreditoINTERBANK()
Dim SQL As String
On Error GoTo hand
    
    If Mid(GridEX1.Value(GridEX1.Columns("Status").Index), 1, 1) = "P" Then
        MsgBox "La planilla esta planeado no se permite generar el Telebanking", vbInformation, "Mensaje del sistema"
        Exit Sub
    End If

    sTit = "Generar Telecredito Interbank"

    If MsgBox("Desea Generar El Telecredito Interbank...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    IMPRIMIR_DOCSALIDA_TELECREDITOINTERBANK
    
    MsgBox "Archivo generado correctamente...", vbInformation, sTit
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "Telebanking"
End Sub

Sub Telebanking()
Dim SQL As String
On Error GoTo hand
    
    If Mid(GridEX1.Value(GridEX1.Columns("Status").Index), 1, 1) = "P" Then
        MsgBox "La planilla esta planeado no se permite generar el Telebanking", vbInformation, "Mensaje del sistema"
        Exit Sub
    End If

    sTit = "Generar Telebanking"

    If MsgBox("Desea Generar El Telebanking...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    IMPRIMIR_DOCSALIDA_TELEBANKING
    
    MsgBox "Archivo generado correctamente...", vbInformation, sTit
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, "Telebanking"
End Sub

Function IMPRIMIR_DOCSALIDA() As Boolean
On Error GoTo errx
Dim strSQL As String
Dim sNomPartida As String
ilin = 0
Set oPrint = New clsPrintFile
    IMPRIMIR_DOCSALIDA = False
    Close #1
            
    DeleteFileStream "C:\TELECREDITOPAGHABEM.txt"
    DeleteFileStream "C:\TELECREDITOPAGHABOB.txt"
    
    DeleteFileStream "C:\TELEBANKINGPAGHABEM.txt"
    DeleteFileStream "C:\TELEBANKINGPAGHABOB.txt"
            
    If GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" Then
        Open "C:\TELECREDITOPAGHABEM.txt" For Output As #1
    Else
        Open "C:\TELECREDITOPAGHABOB.txt" For Output As #1
    End If
    
    sNomPartida = IMPRIME_CAB_DOCSALIDA
    IMPRIME_DET_DOCSALIDA sNomPartida
    
    Close #1
    'If GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" Then
    '    Open "C:\PAGHABEM.txt" For Output As #1
    'Else
    '    Open "C:\PAGHABOB.txt" For Output As #1
    'End If
    'oPrint.SendPrint "c:\Boleta.txt"
    Set oPrint = Nothing
    IMPRIMIR_DOCSALIDA = True
    
Exit Function
errx:
      Aviso err.Description, 3
End Function

Function IMPRIME_CAB_DOCSALIDA() As String
Dim RsPro As ADODB.Recordset, rs As ADODB.Recordset
Dim strCadena As String
Dim varDescripcion As String
Dim sOrden As String
Dim iespacios As Long

    Set RsPro = New ADODB.Recordset
    RsPro.ActiveConnection = cCONNECT
    RsPro.CursorLocation = adUseClient
    RsPro.CursorType = adOpenStatic
    strSQL = "rh_Genera_Archivo_Telecredito '1','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
    "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
    
    RsPro.Open strSQL
      
    strCadena = RsPro!Tipo_Registro + AlExp(RsPro!NTotal_Registro, 6) + Format(Year(RsPro!Fecha), "0000") + Format(Month(RsPro!Fecha), "00") + Format(Day(RsPro!Fecha), "00") + RsPro!Tipo_Pago & RsPro!Tipo_Producto & RsPro!moneda & RsPro!nro_Cuenta_corriente
    strCadena = strCadena + RsPro!importe + Space(40) + RTrim(RsPro!CheckSum1)

    Plin strCadena

End Function

Sub IMPRIME_DET_DOCSALIDA(sNomPartida As String)
Dim rs As ADODB.Recordset
Dim Rsdes As ADODB.Recordset
Dim RsPatr As ADODB.Recordset
Dim varNroReg As Integer
Dim NroReg As Integer
Dim NumTotReg As Integer
Dim strCadena As String
Dim StrTotal As String
Dim varObserv As Integer
Dim varObserv1 As String
Dim i As Integer
Dim iMaxLen As Integer
Dim varDescripcion As String
Dim vFila As Integer
Dim vExcede As Integer
Dim sDescripcion As String, sUnd As String

    Set rs = New ADODB.Recordset
    rs.ActiveConnection = cCONNECT
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenStatic

    strSQL = "rh_Genera_Archivo_Telecredito '2','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"

    rs.Open strSQL

    If rs.RecordCount Then
        rs.MoveFirst
        For i = 1 To rs.RecordCount
            strCadena = rs!TIP_DETALLE_REGISTRO & rs!TIP_DETALLE_PRODUCTO & _
            AlExp(rs!Cod_Cuenta_Deposito, 20) & rs!TipoDoc & AlExp(rs!Nro, 12) & Space(3) & AlExp(rs!Nombre_Empleador, 75) & Space(40) & Space(20) & rs!moneda & AlExp(rs!importe, 17) & _
            rs!Flag_Validad
            Plin strCadena
            rs.MoveNext
        Next
        'Plin " "
        'Plin " "
    End If
End Sub

Function IMPRIMIR_DOCSALIDA_TELEBANKING() As Boolean
On Error GoTo errx
Dim strSQL As String
Dim sNomPartida As String
ilin = 0
Set oPrint = New clsPrintFile
    IMPRIMIR_DOCSALIDA_TELEBANKING = False
    Close #1
    
    DeleteFileStream "C:\TELEBANKINGPAGHABEM.txt"
    DeleteFileStream "C:\TELEBANKINGPAGHABOB.txt"
            
    If GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" Then
        Open "C:\TELEBANKINGPAGHABEM.txt" For Output As #1
    Else
        Open "C:\TELEBANKINGPAGHABOB.txt" For Output As #1
    End If
    
    'sNomPartida = IMPRIME_CAB_DOCSALIDA_TELEBANKING
    IMPRIME_DET_DOCSALIDA_TELEBANKING ""
    
    Close #1
    'If GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" Then
    '    Open "C:\PAGHABEM.txt" For Output As #1
    'Else
    '    Open "C:\PAGHABOB.txt" For Output As #1
    'End If
    'oPrint.SendPrint "c:\Boleta.txt"
    Set oPrint = Nothing
    IMPRIMIR_DOCSALIDA_TELEBANKING = True
    
Exit Function
errx:
      Aviso err.Description, 3
End Function

Sub IMPRIME_DET_DOCSALIDA_TELEBANKING(sNomPartida As String)
Dim rs As ADODB.Recordset

Dim strCadena As String


    Set rs = New ADODB.Recordset
    rs.ActiveConnection = cCONNECT
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenStatic

    strSQL = "rh_Genera_Archivo_Telebanking '2','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"

    rs.Open strSQL

    If rs.RecordCount Then
        rs.MoveFirst
        For i = 1 To rs.RecordCount
            strCadena = rs!Doc_Identidad & rs!Nombre_Empleador & _
            rs!Concepto_Pago & Format(rs!Fec_Pago, "yyyymmdd") & AlExp(rs!importe, 11) & rs!Forma_Pago & _
            rs!Cod_Oficina & rs!Cod_Cuenta & rs!Doc_Identidad & rs!Imp_ITF & rs!CCI
            Plin strCadena
            rs.MoveNext
        Next
        'Plin " "
        'Plin " "
    End If
End Sub

Function IMPRIMIR_DOCSALIDA_TELECREDITOBBVA() As Boolean
On Error GoTo errx
Dim strSQL As String
Dim sNomPartida As String
ilin = 0
Set oPrint = New clsPrintFile
    IMPRIMIR_DOCSALIDA_TELECREDITOBBVA = False

    'sNomPartida = IMPRIME_CAB_DOCSALIDA_TELEBANKING
    IMPRIME_DET_DOCSALIDA_TELECREDITOBBVA ""

    IMPRIMIR_DOCSALIDA_TELECREDITOBBVA = True
    
Exit Function
errx:
      Aviso err.Description, 3
End Function

Sub IMPRIME_DET_DOCSALIDA_TELECREDITOBBVA(sNomPartida As String)
Dim rs As ADODB.Recordset
Dim strCadena As String

    Set rs = New ADODB.Recordset
    rs.ActiveConnection = cCONNECT
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenStatic
    
    strSQL = "exec rh_Genera_Archivo_TelecreditoBBVA '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"

    rs.Open strSQL
End Sub

Function IMPRIMIR_DOCSALIDA_TELECREDITOINTERBANK() As Boolean
On Error GoTo errx
Dim strSQL As String
Dim sNomPartida As String
ilin = 0
Set oPrint = New clsPrintFile
    IMPRIMIR_DOCSALIDA_TELECREDITOINTERBANK = False

    IMPRIME_DET_DOCSALIDA_TELECREDITOINTERBANK ""

    IMPRIMIR_DOCSALIDA_TELECREDITOINTERBANK = True
    
Exit Function
errx:
      Aviso err.Description, 3
End Function

Sub IMPRIME_DET_DOCSALIDA_TELECREDITOINTERBANK(sNomPartida As String)
Dim rs As ADODB.Recordset
Dim strCadena As String

    Set rs = New ADODB.Recordset
    rs.ActiveConnection = cCONNECT
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenStatic
    
    strSQL = "exec rh_Genera_Archivo_TelecreditoInterbank '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"

    rs.Open strSQL
End Sub


Sub ProgramarCorreo()
Dim SQL As String
On Error GoTo hand
    sTit = "Programar Envio de Correo"
    
    If Left(GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index), 2) = "02" Then
        MsgBox "No se programa envio de boletas por adelanto de quincena...", vbInformation, sTit
        Exit Sub
    End If
    
    If Mid(GridEX1.Value(GridEX1.Columns("Status").Index), 1, 1) <> "L" Then
        MsgBox "Status De la Planilla No Lo Permite Realizar Dicha Acción...", vbInformation, sTit
        Exit Sub
    End If

    If MsgBox("Desea Generar la Programación del envio...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
   
    strSQL = "update rh_planilla_mensual_cabecera set Fec_ProgEnvioCorreo='" & DpFec_Correo.Value & "', Cod_Usuario_ProgEnvioCorreo='" & vusu & "', Fec_Registro_ProgEnvioCorreo=getdate() " & _
             "where Cod_Fabrica='" & Txtcod_Fabrica.Text & "' and Tip_Planilla='" & GridEX1.Value(GridEX1.Columns("TIP_PLANILLA").Index) & "' and  Num_Corre_Planilla=" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & " and  Ano='" & GridEX1.Value(GridEX1.Columns("ANO").Index) & "'"

    Call ExecuteSQL(cCONNECT, strSQL)
    
    MsgBox "Programación generada correctamente...", vbInformation, sTit
    
    Call CmdCerrarCorreo_Click
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler err, sTit
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open App.Path & "\Rh_Planilla_SinCuenta.XLT"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index), GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index), GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index), _
    GridEX1.Value(GridEX1.Columns("Ano").Index) & "-" & GridEX1.Value(GridEX1.Columns("Mes").Index), cCONNECT
 
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Function GENERAR_ARCHIVO() As Boolean

ilin = 0
'Set oPrint = New clsPrintFile
    GENERAR_ARCHIVO = False
    Close #1
    'Open "C:\PAGHAB.DAT" For Output As #1
    Open "A:\PAGHAB.DAT" For Output As #1
    GENERA_CABECERA
    GENERA_DETALLE
    
    Close #1
    'oPrint.SendPrint "c:\Boleta.txt"
    'Set oPrint = Nothing
    GENERAR_ARCHIVO = True
    
    MsgBox "Archivo generado satisfactoriamente", vbInformation, "Generacion Archivo Planilla"
    
End Function

Sub GENERA_CABECERA()
Dim RsPro As ADODB.Recordset
Dim strCadena As String

    Set RsPro = New ADODB.Recordset
    RsPro.ActiveConnection = cCONNECT
    RsPro.CursorLocation = adUseClient
    RsPro.CursorType = adOpenStatic
    
    strSQL = "rh_Genera_Archivo_Pagos_Disco '1','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
    "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
    
    RsPro.Open strSQL
      
    strCadena = RsPro!Tipo_Registro & TxtCliente.Text & RsPro!nro_Cuenta_corriente & RsPro!cuenta_maestra & RsPro!Nom_Fabrica
    strCadena = strCadena & RsPro!check_sum & RsPro!Moneda1 & RsPro!importe & Format(dtpFechaPago, "dd") & Format(dtpFechaPago, "mm")

    Plin strCadena

End Sub

Sub GENERA_DETALLE()
Dim rs As ADODB.Recordset
Dim strCadena As String, i As Integer

Set rs = New ADODB.Recordset
rs.ActiveConnection = cCONNECT
rs.CursorLocation = adUseClient
rs.CursorType = adOpenStatic

    strSQL = "rh_Genera_Archivo_Pagos_Disco '2','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"

    rs.Open strSQL

    If rs.RecordCount Then
        rs.MoveFirst

        For i = 1 To rs.RecordCount
            strCadena = "4" & TxtCliente.Text & Mid(rs!Cod_Cuenta_Deposito, 1, 3) & "00" & Mid(rs!Cod_Cuenta_Deposito, 4, 11) & AlExp(rs!Nombre_Empleador, 36) & _
                        rs!moneda & AlExp(rs!importe, 15) & Space(4)
            
            Plin strCadena
            rs.MoveNext
        Next

        Plin " "
        Plin " "
    End If
End Sub

Sub data_boleta_hialpesa_Empleados()
Dim Cadena As String
Dim i As Long
Dim vTrabajador As String
Dim rs As New ADODB.Recordset
Tipo_Impresion = False
Dim vNumFilas_Boleta As Integer

vTrabajador = ""
vNumFilas_Boleta = 50
ContaFilas_Boleta = 20

    Set rs = GetRecordset(cCONNECT, "rh_genera_boleta_hialpesa 'E','002','37'")
    Set oPrint = New clsPrintFile
    Close #1
    Open "c:\BOLETA.txt" For Output As #1
    'Plin Chr(27) + "@"
    Plin Chr(27) & "C" & Chr(51)
    
    rs.MoveFirst

If rs.RecordCount Then
    For i = 1 To rs.RecordCount
        ilin = 0
        Total_Ingresos = 0
        Total_egresos = 0
        Total_Aportes = 0
        
        
        Plin Chr(15) & " "
    
        If vTrabajador <> Trim(rs!Codigo) Then
             Cadena = " "         'If vTrabajador <> "" Then
             '       Plin " "
             '       Plin Chr(12)
             'End If
               
                'ilin = 0
             '   Plin " "
                Plin " "
                Plin " "
                Plin " "
                Plin Space(20) & RPad(Trim(rs!DCategoria), 35, " ") & Space(25) & MonthName(rs!mes) & Space(15) & RTrim(rs!ano)
                Plin " "
                Plin Space(3) & Trim(rs!Codigo) & Space(10) & RPad(Trim(rs!trabajador), 35, " ") & Space(12) & rs!fec_ingreso & Space(12) & rs!Des_ocupacion
                'Plin " "
                Plin " "
                Plin " "
                Plin RPad(Trim(rs!autogenerado), 20, " ") & Space(5) & RPad(Trim(rs!cod_cuspp), 18, " ") & RPad(Trim(rs!Categoria), 8, " ") & Space(7) & AlExp(rs!sueldo_Mensual, 8) & Space(3) & AlExp(rs!Cod_Cuenta_Deposito, 15) & Space(3) & "CREDITO"
                Plin " "
                Plin " "
                Plin " "
                Plin RPad(Trim(rs!fec_cese), 10, " ") & Space(8) & RPad(Trim(rs!Desafp), 25, " ") & Space(19) & RTrim(rs!cod_Cencost)
                Plin " "
                Plin " "
                Plin " "
                Plin " "
                Plin " "
        End If
                 
        vcod_trabajador = Trim(rs!Codigo)

        Do While (vcod_trabajador = "" Or vcod_trabajador = UCase(rs!Codigo))

            ContaFilas_Boleta = ContaFilas_Boleta + 1

            If rs!concepto = "301" Then
                Plin " "
            End If

            If rs!concepto = "501" Then
                Plin " "
            End If

            If Left(rs!concepto, 1) = "1" Then
                If RTrim(rs!concepto) = "101" Then
                    Plin Space(3) & RPad(Trim(rs!Des_Concepto), 38, " ") & Space(0) & RTrim(Str(rs!Dias)) & " DIAS-" & LTrim(Str(rs!horas)) & Space(3) & AlExp(rs!importe, 10)
                Else
                    Plin Space(3) & RPad(Trim(rs!Des_Concepto), 38, " ") & Space(0) & IIf(AlExp(rs!horas, 9) = 0, Space(9), AlExp(rs!horas, 9)) & Space(6) & AlExp(rs!importe, 10)
                End If

                Total_Ingresos = Total_Ingresos + CDbl(IIf(IsNull(rs!importe), 0, rs!importe))
            End If

            If Left(rs!concepto, 1) = "2" Or Left(rs!concepto, 1) = "3" Or Left(rs!concepto, 1) = "4" Then
                Plin Space(3) & RPad(Trim(rs!Des_Concepto), 40, " ") & Space(30) & AlExp(rs!importe, 10)
                Total_egresos = Total_egresos + CDbl(IIf(IsNull(rs!importe), 0, rs!importe))
            End If

            If Left(rs!concepto, 1) = "5" Then
               Plin Space(3) & RPad(Trim(rs!Des_Concepto), 40, " ") & Space(47) & AlExp(rs!importe, 10)
               Total_Aportes = Total_Aportes + CDbl(IIf(IsNull(rs!importe), 0, rs!importe))
            End If

            vcod_trabajador = UCase(rs!Codigo)

            rs.MoveNext
        
            If rs.EOF Then
                Exit Do
            End If
            If vcod_trabajador = UCase(rs!Codigo) Then
                i = i + 1
            End If
        Loop

        Plin " "
        Plin " "
        Plin Space(3) & "TOTAL GENERAL                                          " & AlExp(CDbl(Total_Ingresos), 8) & Space(9) & AlExp(CDbl(Total_egresos), 8) & Space(9) & AlExp(CDbl(Total_Aportes), 8)
        Plin " "
        Plin " "
        Plin " "
        Plin Space(55) & "  NETO A PAGAR                         " & CDbl(Total_Ingresos) - CDbl(Total_egresos)
        
        For Aux = ilin To (vNumFilas_Boleta - 4)
            Plin " "
        Next

        Plin Chr(12)
        
        
'        If ilin > vNumFilas_Boleta Then
'            Plin Chr(12)
'            Tipo_Impresion = False
'        Else
'            If Tipo_Impresion = False Then
'                For Aux = ilin To (vNumFilas_Boleta - 1)
'                    Plin " "
'                Next
'                Tipo_Impresion = True
'                Plin Chr(12)
'                Tipo_Impresion = False
'            End If
'        End If
        
        
        If rs.EOF Then
            Exit For
        End If
    Next
    Close #1
        oPrint.SendPrint "c:\BOLETA.txt"
        Set oPrint = Nothing
        
        ContaFilas_Boleta = 20
        vcod_trabajador = ""
        NetoaPagar = 0
    
End If
End Sub

Public Function DeleteFileStream(ByVal varRutaArchivo As String)
On Error Resume Next
    Dim fs As Scripting.FileSystemObject
    Set fs = New Scripting.FileSystemObject
    
    Dim File1 As Scripting.TextStream
    
    If fs.FileExists(varRutaArchivo) Then
        DeleteFile varRutaArchivo
    End If

End Function

Private Function FinTelecredito() As Boolean
    Close #1
            
    DeleteFileStream "C:\PAGHABEM.txt"
    DeleteFileStream "C:\PAGHABOB.txt"

    Aviso "Se concluyó proceso de Telecrédito .", 2
End Function
