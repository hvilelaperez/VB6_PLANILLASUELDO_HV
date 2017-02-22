VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm_Lectura_Permisos 
   Caption         =   "Lectura de Permisos"
   ClientHeight    =   7800
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   11730
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   5730
      Left            =   50
      TabIndex        =   36
      Top             =   1920
      Width           =   11625
      Begin GridEX20.GridEX GridEX1 
         Height          =   5475
         Left            =   75
         TabIndex        =   37
         Top             =   180
         Width           =   11445
         _ExtentX        =   20188
         _ExtentY        =   9657
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "Frm_Lectura_Permisos.frx":0000
         DataMode        =   1
         HeaderFontName  =   "Verdana"
         HeaderFontBold  =   -1  'True
         HeaderFontSize  =   6.75
         HeaderFontWeight=   700
         FontName        =   "Tahoma"
         ColumnHeaderHeight=   270
         ColumnsCount    =   2
         Column(1)       =   "Frm_Lectura_Permisos.frx":031A
         Column(2)       =   "Frm_Lectura_Permisos.frx":03E2
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Lectura_Permisos.frx":0486
         FormatStyle(2)  =   "Frm_Lectura_Permisos.frx":05AE
         FormatStyle(3)  =   "Frm_Lectura_Permisos.frx":065E
         FormatStyle(4)  =   "Frm_Lectura_Permisos.frx":0712
         FormatStyle(5)  =   "Frm_Lectura_Permisos.frx":07EA
         FormatStyle(6)  =   "Frm_Lectura_Permisos.frx":08A2
         ImageCount      =   1
         ImagePicture(1) =   "Frm_Lectura_Permisos.frx":0982
         PrinterProperties=   "Frm_Lectura_Permisos.frx":0C9C
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   10440
      Top             =   1680
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Height          =   1995
      Left            =   50
      TabIndex        =   1
      Top             =   -60
      Width           =   11655
      Begin VB.Timer Timer2 
         Interval        =   1000
         Left            =   10920
         Top             =   1680
      End
      Begin VB.CommandButton CmdCargar 
         Caption         =   "CargarGrilla"
         Height          =   375
         Left            =   9120
         TabIndex        =   38
         Top             =   1680
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Frame FrmTermino 
         BackColor       =   &H00E0E0E0&
         Caption         =   " Hora de Termino"
         Height          =   1215
         Left            =   9480
         TabIndex        =   29
         Top             =   600
         Width           =   2055
         Begin VB.TextBox TxtTermino 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            TabIndex        =   35
            Text            =   "--"
            Top             =   370
            Width           =   555
         End
         Begin VB.TextBox TxtTermino_Lectura 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            TabIndex        =   34
            Text            =   "--"
            Top             =   765
            Width           =   555
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Lectura"
            Height          =   195
            Index           =   15
            Left            =   195
            TabIndex        =   33
            Top             =   750
            Width           =   540
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   ":"
            Height          =   195
            Index           =   14
            Left            =   1320
            TabIndex        =   32
            Top             =   745
            Width           =   75
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Programada"
            Height          =   195
            Index           =   13
            Left            =   190
            TabIndex        =   31
            Top             =   350
            Width           =   855
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   ":"
            Height          =   195
            Index           =   12
            Left            =   1320
            TabIndex        =   30
            Top             =   350
            Width           =   75
         End
      End
      Begin VB.Frame FrmInicio 
         BackColor       =   &H00E0E0E0&
         Caption         =   " Hora de Inicio"
         Height          =   1215
         Left            =   7320
         TabIndex        =   22
         Top             =   600
         Width           =   2055
         Begin VB.TextBox TxtInicio 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            TabIndex        =   24
            Text            =   "--"
            Top             =   370
            Width           =   555
         End
         Begin VB.TextBox TxtInicio_Lectura 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            TabIndex        =   23
            Text            =   "--"
            Top             =   765
            Width           =   555
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   ":"
            Height          =   195
            Index           =   4
            Left            =   1320
            TabIndex        =   28
            Top             =   350
            Width           =   75
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Programada"
            Height          =   195
            Index           =   5
            Left            =   190
            TabIndex        =   27
            Top             =   350
            Width           =   855
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   ":"
            Height          =   195
            Index           =   8
            Left            =   1320
            TabIndex        =   26
            Top             =   745
            Width           =   75
         End
         Begin VB.Label Lbl1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Lectura"
            Height          =   195
            Index           =   9
            Left            =   195
            TabIndex        =   25
            Top             =   750
            Width           =   540
         End
      End
      Begin VB.TextBox TxtCod_Tipo_Permiso 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6240
         MaxLength       =   3
         TabIndex        =   21
         Top             =   1080
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6240
         MaxLength       =   1
         TabIndex        =   20
         Top             =   240
         Visible         =   0   'False
         Width           =   420
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6705
         MaxLength       =   4
         TabIndex        =   19
         Top             =   240
         Visible         =   0   'False
         Width           =   780
      End
      Begin VB.TextBox TxtCod_TrabajadorA 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6705
         MaxLength       =   4
         TabIndex        =   18
         Top             =   675
         Visible         =   0   'False
         Width           =   780
      End
      Begin VB.TextBox TxtTip_TrabajadorA 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6240
         MaxLength       =   1
         TabIndex        =   17
         Top             =   675
         Visible         =   0   'False
         Width           =   420
      End
      Begin VB.CommandButton CmdActualizar 
         Caption         =   "&Actualizar"
         Height          =   315
         Left            =   5000
         TabIndex        =   15
         Top             =   260
         Width           =   915
      End
      Begin VB.TextBox TxtDes_Tipo_Permiso 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   285
         Left            =   2150
         Locked          =   -1  'True
         TabIndex        =   14
         Text            =   "...."
         Top             =   1140
         Width           =   5000
      End
      Begin VB.TextBox TxtNum_Permiso 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9240
         MaxLength       =   6
         TabIndex        =   13
         Top             =   120
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Trabajador 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   285
         Left            =   2150
         Locked          =   -1  'True
         TabIndex        =   4
         Text            =   "...."
         Top             =   745
         Width           =   5000
      End
      Begin VB.TextBox TxtNum_Documento 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2150
         MaxLength       =   10
         TabIndex        =   0
         Top             =   265
         Width           =   1785
      End
      Begin VB.TextBox TxtNom_TrabajadorA 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   285
         Left            =   2150
         Locked          =   -1  'True
         TabIndex        =   3
         Text            =   "...."
         Top             =   1560
         Width           =   5000
      End
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "&Buscar"
         Height          =   315
         Left            =   4080
         TabIndex        =   2
         Top             =   260
         Width           =   915
      End
      Begin VB.Label LblFecha 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ".."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   240
         Left            =   10600
         TabIndex        =   39
         Top             =   240
         Width           =   90
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ".."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   240
         Left            =   11400
         TabIndex        =   16
         Top             =   240
         Width           =   90
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Trabajador"
         Height          =   195
         Index           =   26
         Left            =   120
         TabIndex        =   12
         Top             =   720
         Width           =   765
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Documento Nro."
         Height          =   195
         Index           =   25
         Left            =   135
         TabIndex        =   11
         Top             =   285
         Width           =   1170
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Permiso"
         Height          =   195
         Index           =   27
         Left            =   120
         TabIndex        =   10
         Top             =   1125
         Width           =   1140
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Aprobado Jefe Inmediato"
         Height          =   195
         Index           =   28
         Left            =   120
         TabIndex        =   9
         Top             =   1545
         Width           =   1770
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   0
         Left            =   2020
         TabIndex        =   8
         Top             =   285
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   1
         Left            =   2020
         TabIndex        =   7
         Top             =   720
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   2
         Left            =   2020
         TabIndex        =   6
         Top             =   1125
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   3
         Left            =   2020
         TabIndex        =   5
         Top             =   1550
         Width           =   75
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   11520
      Top             =   1200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Lectura_Permisos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String, sTit As String
Const INTERVALO_EN_MINUTOS As Integer = 5

Private Sub CmdActualizar_Click()
On Error GoTo hand
Dim oRs As ADODB.Recordset

    If Len(RTrim(TxtNum_Documento)) > 5 And Len(TxtCod_Trabajador) > 0 And Len(TxtNum_Permiso.Text) > 0 Then

       strSQL = "SELECT count(*) FROM Rh_Permiso WHERE Num_Permiso='" & TxtNum_Permiso.Text & "' and Flg_Estado NOT IN('L')"
       If (DevuelveCampo(strSQL, cCONNECT)) = 0 Then MsgBox "El Permiso se encuentra Cerrado...", vbCritical: Exit Sub
        
       'EXEC Rh_MAN_Permiso_Lectura 'L','000008','09/11/2018','005','E','2787','08','01','SISTEMAS'
       strSQL = "EXEC Rh_MAN_Permiso_Lectura 'L','" & TxtNum_Permiso.Text & "','" & Format(Date, "DD/MM/YYYY") & "','" & TxtCod_Tipo_Permiso.Text & "','" & TxtTip_Trabajador.Text & "','" & TxtCod_Trabajador.Text & "','" & Format(Hour(Time), "00") & "','" & Format(Minute(Time), "00") & "','" & vusu & "'"
       ExecuteSQL cCONNECT, strSQL
       
       Call CmdCargar_Click
       Call Limpiar
       TxtNum_Documento.Text = ""
       TxtNum_Documento.SetFocus
    End If
Exit Sub
hand:
ErrorHandler err, "Lectura de Permiso"
End Sub

Private Sub CmdBuscar_Click()
On Error GoTo hand
Dim oRs As ADODB.Recordset

If Len(RTrim(TxtNum_Documento)) > 5 Then
        
    strSQL = "EXEC Rh_Muestra_Permiso_Trabajador '" & RTrim(TxtNum_Documento.Text) & "','" & Format(Date, "DD/MM/YYYY") & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If oRs.RecordCount = 0 Then Exit Sub
    
    TxtNum_Permiso.Text = oRs.Fields("Num_Permiso").Value
    TxtTip_Trabajador.Text = oRs.Fields("Tip_Trabajador").Value
    TxtCod_Trabajador.Text = oRs.Fields("Cod_Trabajador").Value
    TxtNom_Trabajador.Text = oRs.Fields("Nom_Trabajador").Value
    
    TxtTip_TrabajadorA.Text = oRs.Fields("Tip_Trabajador_Aprob").Value
    TxtCod_TrabajadorA.Text = oRs.Fields("Cod_Trabajador_Aprob").Value
    TxtNom_TrabajadorA.Text = oRs.Fields("Nom_Trabajador_Aprob").Value
    
    TxtCod_Tipo_Permiso.Text = oRs.Fields("Cod_Tipo_Permiso").Value
    TxtDes_Tipo_Permiso.Text = oRs.Fields("Des_Tipo_Permiso").Value
            
    TxtInicio.Text = oRs.Fields("Inicio").Value
    TxtInicio_Lectura.Text = oRs.Fields("Inicio_Lectura").Value
    
    TxtTermino.Text = oRs.Fields("Termino").Value
    TxtTermino_Lectura.Text = oRs.Fields("Termino_Lectura").Value
    
    If oRs.Fields("Flg_HoraInicio").Value = "S" Then FrmInicio.Visible = True Else FrmInicio.Visible = False
    If oRs.Fields("Flg_HoraTermino").Value = "S" Then FrmTermino.Visible = True Else FrmTermino.Visible = False

End If
Exit Sub
hand:
ErrorHandler err, "Buscar Permiso"
End Sub

Private Sub CmdCargar_Click()
On Error GoTo Err_Buscar
    'EXEC Rh_Muestra_Permiso_Dia ''
   strSQL = "EXEC Rh_Muestra_Permiso_Dia '" & Format(Date, "DD/MM/YYYY") & "'"

   Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

   GridEX1.Columns("Num_Permiso").Width = 800
   GridEX1.Columns("Fec_Permiso").Width = 1100
   GridEX1.Columns("Tip_Trabajador").Width = 0
   GridEX1.Columns("Cod_Trabajador").Width = 0
   GridEX1.Columns("Nom_Trabajador").Width = 2500
   GridEX1.Columns("Nro_DocIde").Width = 1000
   GridEX1.Columns("Cod_Tipo_Permiso").Width = 0
   GridEX1.Columns("Des_Tipo_Permiso").Width = 3000
   GridEX1.Columns("Flg_HoraInicio").Width = 0
   GridEX1.Columns("Flg_HoraTermino").Width = 0
   
   GridEX1.Columns("Tip_Trabajador_Aprob").Width = 0
   GridEX1.Columns("Cod_Trabajador_Aprob").Width = 0
   GridEX1.Columns("Nom_Trabajador_Aprob").Width = 3500
   GridEX1.Columns("Inicio").Width = 750
   GridEX1.Columns("Termino").Width = 750
   GridEX1.Columns("Inicio_Lectura").Width = 750
   GridEX1.Columns("Termino_Lectura").Width = 750
   GridEX1.Columns("Flg_Estado").Width = 750
   GridEX1.Columns("Orden").Width = 0

   GridEX1.Columns("Num_Permiso").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Fec_Permiso").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Nro_DocIde").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Des_Tipo_Permiso").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Nom_Trabajador").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Nom_Trabajador_Aprob").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Inicio").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Termino").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Inicio_Lectura").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Termino_Lectura").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Flg_Estado").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Num_Permiso").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Fec_Permiso").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Nro_DocIde").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Des_Tipo_Permiso").TextAlignment = jgexAlignLeft
   GridEX1.Columns("Nom_Trabajador").TextAlignment = jgexAlignLeft
   GridEX1.Columns("Nom_Trabajador_Aprob").TextAlignment = jgexAlignLeft
   GridEX1.Columns("Inicio").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Termino").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Inicio_Lectura").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Termino_Lectura").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Flg_Estado").TextAlignment = jgexAlignCenter

   GridEX1.Columns("Num_Permiso").Caption = "Permiso"
   GridEX1.Columns("Fec_Permiso").Caption = "Fec.Permiso"
   GridEX1.Columns("Nro_DocIde").Caption = "Nro.DocIde"
   GridEX1.Columns("Des_Tipo_Permiso").Caption = "Tipo de Permiso"
   GridEX1.Columns("Nom_Trabajador").Caption = "Nombre de Trabajador"
   GridEX1.Columns("Nom_Trabajador_Aprob").Caption = "Nombre de JI"
   GridEX1.Columns("Inicio").Caption = "HI Prog"
   GridEX1.Columns("Termino").Caption = "HT Prog"
   GridEX1.Columns("Inicio_Lectura").Caption = "HI Lect"
   GridEX1.Columns("Termino_Lectura").Caption = "HT Lect"
   GridEX1.Columns("Flg_Estado").Caption = "Estado"

Exit Sub
Err_Buscar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Aviso"
End Sub

Private Sub Form_Load()

    LblFecha.Caption = Format(Date, "dd/mm/yyyy")
    Label1.Caption = Format(Hour(Time), "00") + ":" + Format(Minute(Time), "00") + ":" + Format(Second(Time), "00")
        
    Call Limpiar
    Call CmdCargar_Click
End Sub

Private Sub Timer1_Timer()
Dim Hora As Variant
Hora = Time

Label1.Caption = Format(Hour(Hora), "00") + ":" + Format(Minute(Hora), "00") + ":" + Format(Second(Hora), "00")
End Sub

Private Sub Limpiar()
    TxtNum_Permiso.Text = ""
    TxtTip_Trabajador.Text = ""
    TxtCod_Trabajador.Text = ""
    TxtNom_Trabajador.Text = ""
    
    TxtTip_TrabajadorA.Text = ""
    TxtCod_TrabajadorA.Text = ""
    TxtNom_TrabajadorA.Text = ""
    
    TxtCod_Tipo_Permiso.Text = ""
    TxtDes_Tipo_Permiso.Text = ""
            
    TxtInicio.Text = ""
    TxtInicio_Lectura.Text = ""
    
    TxtTermino.Text = ""
    TxtTermino_Lectura.Text = ""
    
    FrmInicio.Visible = False
    FrmTermino.Visible = False

End Sub

Private Sub Timer2_Timer()
'se actualizada cada 5400 = 15 minutos
' variable estática para acumular la cantidad de segundos
Static Temp_Seg As Long
' incrementa
Temp_Seg = Temp_Seg + 1
If (Temp_Seg * 60) >= (INTERVALO_EN_MINUTOS * 60) * 60 Then
   ' reestablece
   Temp_Seg = 0
   Call CmdCargar_Click
End If
End Sub

Private Sub TxtNum_Documento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call CmdBuscar_Click
Else
    Call Limpiar
End If
End Sub
