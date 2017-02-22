VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frm_Show_GenerarPlanillaBono 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Generacion De Planilla >> Bono <<"
   ClientHeight    =   6270
   ClientLeft      =   1290
   ClientTop       =   1170
   ClientWidth     =   12555
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6270
   ScaleWidth      =   12555
   Begin VB.PictureBox FrmGenerarTelecredito 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2490
      Left            =   3840
      ScaleHeight     =   2460
      ScaleWidth      =   5235
      TabIndex        =   10
      Top             =   1560
      Visible         =   0   'False
      Width           =   5265
      Begin VB.PictureBox Frm1 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2305
         Left            =   -10
         ScaleHeight     =   2280
         ScaleWidth      =   5265
         TabIndex        =   11
         Top             =   -10
         Width           =   5300
         Begin VB.CommandButton CmdGenerarTelecreditoCerrar 
            Caption         =   "&Cerrar"
            Height          =   310
            Left            =   3720
            TabIndex        =   12
            Top             =   1830
            Width           =   1335
         End
         Begin VB.Image ImgBBVA 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   520
            Left            =   2895
            MouseIcon       =   "frm_Show_GenerarPlanillaBono.frx":0000
            MousePointer    =   99  'Custom
            Picture         =   "frm_Show_GenerarPlanillaBono.frx":030A
            Stretch         =   -1  'True
            ToolTipText     =   "Generar Telecredito >> BBVA Continental <<"
            Top             =   900
            Width           =   2070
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
            Left            =   195
            TabIndex        =   15
            Top             =   1900
            Width           =   1275
         End
         Begin VB.Image ImgScotiabank 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   525
            Left            =   240
            MouseIcon       =   "frm_Show_GenerarPlanillaBono.frx":1039
            MousePointer    =   99  'Custom
            Picture         =   "frm_Show_GenerarPlanillaBono.frx":1343
            ToolTipText     =   "Generar Telebanking >> Scotiabank>>"
            Top             =   2040
            Visible         =   0   'False
            Width           =   2070
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   1
            X1              =   0
            X2              =   5280
            Y1              =   1680
            Y2              =   1680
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
            TabIndex        =   14
            Top             =   480
            Width           =   2955
         End
         Begin VB.Image ImgBCP 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   495
            Left            =   195
            MouseIcon       =   "frm_Show_GenerarPlanillaBono.frx":481D
            MousePointer    =   99  'Custom
            Picture         =   "frm_Show_GenerarPlanillaBono.frx":4B27
            ToolTipText     =   "Generar Telecredito >> BCP <<"
            Top             =   900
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
            Left            =   0
            TabIndex        =   13
            Top             =   55
            Width           =   5250
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   0
            X1              =   0
            X2              =   5880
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
      TabIndex        =   2
      Top             =   -60
      Width           =   12495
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
         Picture         =   "frm_Show_GenerarPlanillaBono.frx":7CD1
         Style           =   1  'Graphical
         TabIndex        =   9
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
         Left            =   4530
         TabIndex        =   5
         Top             =   420
         Width           =   2415
      End
      Begin VB.TextBox Txt_Tipo 
         Alignment       =   2  'Center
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
         Left            =   4020
         TabIndex        =   4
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
         TabIndex        =   3
         Top             =   420
         Width           =   2865
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Alignment       =   2  'Center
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
         Left            =   7200
         TabIndex        =   16
         Top             =   405
         Width           =   975
         _ExtentX        =   1720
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
         CustomFormat    =   "yyyy"
         Format          =   105316355
         CurrentDate     =   37887
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "AÑO"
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
         Left            =   7200
         TabIndex        =   17
         Top             =   220
         Width           =   345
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
         Left            =   3990
         TabIndex        =   7
         Top             =   220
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
         TabIndex        =   6
         Top             =   220
         Width           =   705
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4695
      Left            =   30
      TabIndex        =   8
      Top             =   810
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   8281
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
      ImagePicture1   =   "frm_Show_GenerarPlanillaBono.frx":7DD3
      DataMode        =   1
      HeaderFontName  =   "Verdana"
      HeaderFontBold  =   -1  'True
      HeaderFontSize  =   6.75
      HeaderFontWeight=   700
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   270
      ColumnsCount    =   2
      Column(1)       =   "frm_Show_GenerarPlanillaBono.frx":8125
      Column(2)       =   "frm_Show_GenerarPlanillaBono.frx":81ED
      FormatStylesCount=   8
      FormatStyle(1)  =   "frm_Show_GenerarPlanillaBono.frx":8291
      FormatStyle(2)  =   "frm_Show_GenerarPlanillaBono.frx":83B9
      FormatStyle(3)  =   "frm_Show_GenerarPlanillaBono.frx":8469
      FormatStyle(4)  =   "frm_Show_GenerarPlanillaBono.frx":851D
      FormatStyle(5)  =   "frm_Show_GenerarPlanillaBono.frx":85F5
      FormatStyle(6)  =   "frm_Show_GenerarPlanillaBono.frx":86AD
      FormatStyle(7)  =   "frm_Show_GenerarPlanillaBono.frx":878D
      FormatStyle(8)  =   "frm_Show_GenerarPlanillaBono.frx":8C45
      ImageCount      =   1
      ImagePicture(1) =   "frm_Show_GenerarPlanillaBono.frx":9091
      PrinterProperties=   "frm_Show_GenerarPlanillaBono.frx":93E3
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   630
      Left            =   1110
      TabIndex        =   1
      Top             =   5565
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   1111
      Custom          =   $"frm_Show_GenerarPlanillaBono.frx":95BB
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1230
      ControlHeigth   =   600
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
Attribute VB_Name = "frm_Show_GenerarPlanillaBono"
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
        
    FrmGenerarTelecredito.Top = 1200
    FrmGenerarTelecredito.Left = 3640
    FrmGenerarTelecredito.Width = 5310
    FrmGenerarTelecredito.Height = 2325
    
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
            
            With Frm_IngPlanillaBono
                .sTipo = Txt_Tipo
                .scod_fabrica = Txtcod_Fabrica
                .Saccion = "I"

                .FraAnomes.Visible = True
                .Show 1
            End With
            
            Call mostrar
            
        Case "DETALLE"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            With Frm_Show_IngConceptos_Bono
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
             Frm_ShowPlanilla_Consulta_Bono.Stip_planilla = Txt_Tipo
             Frm_ShowPlanilla_Consulta_Bono.TxtTip_Trabajador = Txt_Tipo
             Frm_ShowPlanilla_Consulta_Bono.Snum_corre_planilla = GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index)
             Frm_ShowPlanilla_Consulta_Bono.Txtcod_Fabrica = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
             Frm_ShowPlanilla_Consulta_Bono.TxtNom_Fabrica = TxtNom_Fabrica.Text
             Frm_ShowPlanilla_Consulta_Bono.SANO = GridEX1.Value(GridEX1.Columns("Ano").Index)
             Frm_ShowPlanilla_Consulta_Bono.SMES = GridEX1.Value(GridEX1.Columns("Mes").Index)
             Frm_ShowPlanilla_Consulta_Bono.fSubsidioS = GridEX1.Value(GridEX1.Columns("Flg_Subsidio_Semanal").Index)
             Frm_ShowPlanilla_Consulta_Bono.fSubsidioM = GridEX1.Value(GridEX1.Columns("Flg_Subsidio_Mensual").Index)
             Frm_ShowPlanilla_Consulta_Bono.sFlg_Gratificacion = GridEX1.Value(GridEX1.Columns("Flg_Gratificacion").Index)
             
             If GridEX1.Value(GridEX1.Columns("Tip_PLanilla").Index) = "E" Then
                Frm_ShowPlanilla_Consulta_Bono.Caption = "Consulta Planilla Empleados : " + GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index)
             Else
                Frm_ShowPlanilla_Consulta_Bono.Caption = "Consulta Planilla Obreros :  " + GridEX1.Value(GridEX1.Columns("Clase_Planilla").Index)
             End If
             Frm_ShowPlanilla_Consulta_Bono.sopcion = "1"
             Frm_ShowPlanilla_Consulta_Bono.mostrar
             Frm_ShowPlanilla_Consulta_Bono.Show 1
        
        Case "TELECREDITO"
             If GridEX1.RowCount = 0 Then Exit Sub
             'If Left(GridEX1.Value(GridEX1.Columns("Status").Index), 1) <> "C" Then
             '   MsgBox "Status De la Planilla No Lo Permite...?", vbQuestion + vbYesNo, sTit
             '   Exit Sub
             'End If
             FrmGenerarTelecredito.Visible = True
                      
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

Private Sub ImgBBVA_Click()
    Call TelecreditoBBVA
End Sub

Private Sub ImgBCP_Click()
    Call Telecredito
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
    strSQL = "Rh_Muestra_Planilas_Generadas_Bono '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & vusu & "','" & Format(dtpAnoMes, "yyyy") & "'"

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
        
'        If Txtcod_Fabrica = "002" Then
            .Columns("Mes").Caption = "MES"
'        Else
'            .Columns("Mes").Caption = "SEM"
'        End If
        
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
                strSQL = "RH_Calculador_Planilla_Mensual_Bono '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
            Case "02"
                strSQL = "RH_Calculador_Planilla_Mensual_Bono_Cts '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
            Case "03"
                strSQL = "RH_Calculador_Planilla_Mensual_Bono_Gratificacion '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
        End Select
   End If
   
   If strSQL <> "" Then
        Screen.MousePointer = vbHourglass
        Call ExecuteSQL(cCONNECT, strSQL)
        Screen.MousePointer = vbDefault
        MsgBox "Planilla generada satisfactoriamente...", vbInformation, Me.Caption
   Else
        MsgBox "Clase de Planilla no identificada para el calculo automatico......", vbExclamation, Me.Caption
   End If
   
Exit Sub
lblError:
    Screen.MousePointer = vbDefault
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
    Exit Sub
End Sub

Sub REVERTIR()
Dim SQL As String
On Error GoTo hand
    
   sTit = "REVERTIR PLANILLA DE TRABAJADORES"
    
   If MsgBox("Desea Revertir Planilla...?", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
 
   SQL = "RH_REVERSION_PLANILLAS_ANO_MES_BONO '" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & Txt_Tipo & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
        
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
Function IMPRIMIR_DOCSALIDA_TELECREDITOBBVA() As Boolean
On Error GoTo errx
Dim strSQL As String
Dim sNomPartida As String
ilin = 0
Set oPrint = New clsPrintFile
    IMPRIMIR_DOCSALIDA_TELECREDITOBBVA = False
    Close #1
    
    DeleteFileStream "C:\TELECREDITOBBVAPAGHABEM_BONO.txt"
    DeleteFileStream "C:\TELECREDITOBBVAPAGHABOB_BONO.txt"
            
    If GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" Then
        Open "C:\TELECREDITOBBVAPAGHABEM_BONO.txt" For Output As #1
    Else
        Open "C:\TELECREDITOBBVAPAGHABOB_BONO.txt" For Output As #1
    End If
    
    'sNomPartida = IMPRIME_CAB_DOCSALIDA_TELEBANKING
    IMPRIME_DET_DOCSALIDA_TELECREDITOBBVA ""
    
    Close #1
    'If GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) = "E" Then
    '    Open "C:\PAGHABEM.txt" For Output As #1
    'Else
    '    Open "C:\PAGHABOB.txt" For Output As #1
    'End If
    'oPrint.SendPrint "c:\Boleta.txt"
    Set oPrint = Nothing
    IMPRIMIR_DOCSALIDA_TELECREDITOBBVA = True
    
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
Dim I As Integer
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
        For I = 1 To rs.RecordCount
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
Sub IMPRIME_DET_DOCSALIDA_TELECREDITOBBVA(sNomPartida As String)
Dim rs As ADODB.Recordset
Dim rs2 As ADODB.Recordset
Dim strCadena As String


    Set rs = New ADODB.Recordset
    rs.ActiveConnection = cCONNECT
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenStatic
    
    Set rs2 = New ADODB.Recordset
    rs2.ActiveConnection = cCONNECT
    rs2.CursorLocation = adUseClient
    rs2.CursorType = adOpenStatic

    strSQL = "exec rh_Genera_Archivo_TelecreditoBBVA_Bono '1','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"

    rs.Open strSQL

    If rs.RecordCount Then
        rs.MoveFirst
        strCadena = rs!Texto
        Plin strCadena
        
        strSQL = "exec rh_Genera_Archivo_TelecreditoBBVA_Bono '2','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
            "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"
    
        rs2.Open strSQL
        
        For I = 1 To rs2.RecordCount
            strCadena = rs2!Texto
            Plin strCadena
            rs2.MoveNext
        Next
        'Plin " "
        'Plin " "
    End If
End Sub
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
        For I = 1 To rs.RecordCount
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
Dim strCadena As String, I As Integer

Set rs = New ADODB.Recordset
rs.ActiveConnection = cCONNECT
rs.CursorLocation = adUseClient
rs.CursorType = adOpenStatic

    strSQL = "rh_Genera_Archivo_Pagos_Disco '2','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & _
        "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index) & "','" & vusu & "','" & ComputerName & "'"

    rs.Open strSQL

    If rs.RecordCount Then
        rs.MoveFirst

        For I = 1 To rs.RecordCount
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
Dim I As Long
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
    For I = 1 To rs.RecordCount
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
                Plin Space(3) & Trim(rs!Codigo) & Space(10) & RPad(Trim(rs!trabajador), 35, " ") & Space(12) & rs!fec_ingreso & Space(12) & rs!des_ocupacion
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
                I = I + 1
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
