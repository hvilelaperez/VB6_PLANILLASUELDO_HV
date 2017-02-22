VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Mantenimiento_Permisos 
   Caption         =   "Mantenimiento de Permiso"
   ClientHeight    =   8340
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8340
   ScaleWidth      =   11730
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   6330
      Left            =   50
      TabIndex        =   18
      Top             =   1920
      Width           =   11625
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   3210
         Left            =   9960
         TabIndex        =   19
         Top             =   165
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   5662
         Custom          =   $"frm_Mantenimiento_Permisos.frx":0000
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1520
         ControlHeigth   =   550
         ControlSeparator=   110
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   6075
         Left            =   75
         TabIndex        =   20
         Top             =   180
         Width           =   9885
         _ExtentX        =   17436
         _ExtentY        =   10716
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
         ImagePicture1   =   "frm_Mantenimiento_Permisos.frx":0193
         DataMode        =   1
         HeaderFontName  =   "Verdana"
         HeaderFontBold  =   -1  'True
         HeaderFontSize  =   6.75
         HeaderFontWeight=   700
         FontName        =   "Tahoma"
         ColumnHeaderHeight=   270
         ColumnsCount    =   2
         Column(1)       =   "frm_Mantenimiento_Permisos.frx":04AD
         Column(2)       =   "frm_Mantenimiento_Permisos.frx":0575
         FormatStylesCount=   6
         FormatStyle(1)  =   "frm_Mantenimiento_Permisos.frx":0619
         FormatStyle(2)  =   "frm_Mantenimiento_Permisos.frx":0741
         FormatStyle(3)  =   "frm_Mantenimiento_Permisos.frx":07F1
         FormatStyle(4)  =   "frm_Mantenimiento_Permisos.frx":08A5
         FormatStyle(5)  =   "frm_Mantenimiento_Permisos.frx":097D
         FormatStyle(6)  =   "frm_Mantenimiento_Permisos.frx":0A35
         ImageCount      =   1
         ImagePicture(1) =   "frm_Mantenimiento_Permisos.frx":0B15
         PrinterProperties=   "frm_Mantenimiento_Permisos.frx":0E2F
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Height          =   1995
      Left            =   50
      TabIndex        =   0
      Top             =   -60
      Width           =   11655
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "&Buscar"
         Height          =   550
         Left            =   10000
         TabIndex        =   21
         Top             =   720
         Width           =   1520
      End
      Begin VB.TextBox TxtTip_TrabajadorA 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2040
         MaxLength       =   1
         TabIndex        =   14
         Top             =   1115
         Width           =   420
      End
      Begin VB.TextBox TxtCod_TrabajadorA 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2505
         MaxLength       =   4
         TabIndex        =   13
         Top             =   1115
         Width           =   780
      End
      Begin VB.TextBox TxtNom_TrabajadorA 
         Height          =   285
         Left            =   3325
         TabIndex        =   12
         Top             =   1115
         Width           =   5675
      End
      Begin VB.TextBox TxtNum_Permiso 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   8265
         MaxLength       =   6
         TabIndex        =   10
         Top             =   265
         Width           =   735
      End
      Begin VB.TextBox TxtDes_Tipo_Permiso 
         Height          =   285
         Left            =   2825
         TabIndex        =   2
         Top             =   265
         Width           =   3705
      End
      Begin VB.TextBox TxtCod_Tipo_Permiso 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2040
         MaxLength       =   3
         TabIndex        =   1
         Top             =   265
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   3325
         TabIndex        =   5
         Top             =   685
         Width           =   5675
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2505
         MaxLength       =   4
         TabIndex        =   4
         Top             =   685
         Width           =   780
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2040
         MaxLength       =   1
         TabIndex        =   3
         Top             =   685
         Width           =   420
      End
      Begin MSComCtl2.DTPicker dtpDesde 
         Height          =   315
         Left            =   2040
         TabIndex        =   8
         Top             =   1500
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   81330177
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker dtpHasta 
         Height          =   315
         Left            =   4920
         TabIndex        =   9
         Top             =   1500
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   81330177
         CurrentDate     =   37543
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   5
         Left            =   8160
         TabIndex        =   27
         Top             =   285
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   4
         Left            =   4800
         TabIndex        =   26
         Top             =   1550
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   3
         Left            =   1920
         TabIndex        =   25
         Top             =   1550
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   2
         Left            =   1920
         TabIndex        =   24
         Top             =   1125
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   1
         Left            =   1920
         TabIndex        =   23
         Top             =   720
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ":"
         Height          =   195
         Index           =   0
         Left            =   1920
         TabIndex        =   22
         Top             =   285
         Width           =   75
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Hasta"
         Height          =   195
         Index           =   24
         Left            =   4080
         TabIndex        =   17
         Top             =   1550
         Width           =   420
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Permiso del"
         Height          =   195
         Index           =   28
         Left            =   120
         TabIndex        =   16
         Top             =   1550
         Width           =   810
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Aprobado Jefe Inmediato"
         Height          =   195
         Index           =   27
         Left            =   120
         TabIndex        =   15
         Top             =   1125
         Width           =   1770
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Permiso Nro."
         Height          =   195
         Index           =   29
         Left            =   6840
         TabIndex        =   11
         Top             =   285
         Width           =   900
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Permiso"
         Height          =   195
         Index           =   25
         Left            =   135
         TabIndex        =   7
         Top             =   285
         Width           =   1140
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Trabajador"
         Height          =   195
         Index           =   26
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   765
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   8880
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Mantenimiento_Permisos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public Descripcion As String, TipoAdd As String
Public Cod_Fabrica As String

Dim strSQL As String, sTit As String
Dim rs As ADODB.Recordset
Dim varBusqueda As String

Private Sub CmdBuscar_Click()
    Call Buscar
End Sub

Private Sub Form_Load()
Dim sSeguridad  As String

sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
Me.FunctButt1.FunctionsUser = sSeguridad

Cod_Fabrica = "001"

dtpDesde.Value = Date
dtpDesde.Value = ""

dtpHasta.Value = Date
dtpHasta.Value = ""
    
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim Num_Permiso As String
    Select Case ActionName
        Case "ADICIONAR"
            
            Load Frm_Mantenimiento_Permisos_Detalle
            
            Frm_Mantenimiento_Permisos_Detalle.Caption = "Adicionar Permiso"
            Frm_Mantenimiento_Permisos_Detalle.vAccion = "A"
            Frm_Mantenimiento_Permisos_Detalle.DtFecha.Value = Now()
            
            strSQL = "SELECT TOP 1 NUM_PERMISO FROM RH_PERMISO ORDER BY NUM_PERMISO DESC"
            Num_Permiso = DevuelveCampo(strSQL, cCONNECT)
            
            If Len(Num_Permiso) = 0 Then Num_Permiso = "000001" Else Num_Permiso = Format(CLng(Num_Permiso) + 1, "000000")
            
            Frm_Mantenimiento_Permisos_Detalle.TxtNum_Permiso = Num_Permiso
            Frm_Mantenimiento_Permisos_Detalle.Carga_Grilla

            Frm_Mantenimiento_Permisos_Detalle.Show 1
            Set Frm_Mantenimiento_Permisos_Detalle = Nothing

        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            strSQL = "SELECT count(*) FROM Rh_Permiso WHERE Num_Permiso='" & GridEX1.Value(GridEX1.Columns("Num_Permiso").Index) & "' and Flg_Estado='P'"
            If (DevuelveCampo(strSQL, cCONNECT)) = 0 Then MsgBox "El Registro no Puede ser Modificado...", vbCritical: Exit Sub
            
            Load Frm_Mantenimiento_Permisos_Detalle

            Frm_Mantenimiento_Permisos_Detalle.Caption = "Modificar Permiso"
            Frm_Mantenimiento_Permisos_Detalle.vAccion = "M"
            Frm_Mantenimiento_Permisos_Detalle.TxtNum_Permiso.Text = GridEX1.Value(GridEX1.Columns("Num_Permiso").Index)
            Frm_Mantenimiento_Permisos_Detalle.DtFecha.Value = GridEX1.Value(GridEX1.Columns("Fec_Permiso").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtCod_Tipo_Permiso.Text = GridEX1.Value(GridEX1.Columns("Cod_Tipo_Permiso").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtDes_Tipo_Permiso.Text = GridEX1.Value(GridEX1.Columns("Des_Tipo_Permiso").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtTip_TrabajadorA.Text = GridEX1.Value(GridEX1.Columns("Tip_Trabajador_Aprob").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtCod_TrabajadorA.Text = GridEX1.Value(GridEX1.Columns("Cod_Trabajador_Aprob").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtNom_TrabajadorA.Text = GridEX1.Value(GridEX1.Columns("Nombres_Aprob").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtGlosa.Text = GridEX1.Value(GridEX1.Columns("Glosa").Index)
            
            If Len(Trim(GridEX1.Value(GridEX1.Columns("Inicio_Hora").Index))) > 0 Then Frm_Mantenimiento_Permisos_Detalle.DtHor_Inicio.Hour = GridEX1.Value(GridEX1.Columns("Inicio_Hora").Index)
            If Len(Trim(GridEX1.Value(GridEX1.Columns("Inicio_Minuto").Index))) > 0 Then Frm_Mantenimiento_Permisos_Detalle.DtMin_Inicio.Minute = GridEX1.Value(GridEX1.Columns("Inicio_Minuto").Index)
            If Len(Trim(GridEX1.Value(GridEX1.Columns("Termino_Hora").Index))) > 0 Then Frm_Mantenimiento_Permisos_Detalle.DtHor_Termino.Hour = GridEX1.Value(GridEX1.Columns("Termino_Hora").Index)
            If Len(Trim(GridEX1.Value(GridEX1.Columns("Termino_Minuto").Index))) > 0 Then Frm_Mantenimiento_Permisos_Detalle.DtMin_Termino.Minute = GridEX1.Value(GridEX1.Columns("Termino_Minuto").Index)
            
            Frm_Mantenimiento_Permisos_Detalle.Valida_Flg_Hora
            Frm_Mantenimiento_Permisos_Detalle.Carga_Grilla

            Frm_Mantenimiento_Permisos_Detalle.Show 1
            Set Frm_Mantenimiento_Permisos_Detalle = Nothing
                           
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub

            strSQL = "SELECT count(*) FROM Rh_Permiso WHERE Num_Permiso='" & GridEX1.Value(GridEX1.Columns("Num_Permiso").Index) & "' and Flg_Estado='P'"
            If (DevuelveCampo(strSQL, cCONNECT)) = 0 Then MsgBox "El Registro no Puede ser Modificado...", vbCritical: Exit Sub
            
            If MsgBox("Esta Usted Seguro de Eliminar el Registro...", vbCritical + vbYesNo + vbDefaultButton2, "Aviso") = vbNo Then Exit Sub
            'EXEC Rh_MAN_Permiso 'A','000001','08/11/2018','001','E','0001','08','00','10','15','','SISTEMAS'
            strSQL = "EXEC Rh_MAN_Permiso 'D','" & GridEX1.Value(GridEX1.Columns("Num_Permiso").Index) & "','" & GridEX1.Value(GridEX1.Columns("Fec_Permiso").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Tipo_Permiso").Index) & "','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador_Aprob").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Trabajador_Aprob").Index) & "','','','','','',''"
            ExecuteSQL cCONNECT, strSQL

            Call Buscar
        Case "CONSULTAR"
            If GridEX1.RowCount = 0 Then Exit Sub

            Load Frm_Mantenimiento_Permisos_Detalle

            Frm_Mantenimiento_Permisos_Detalle.Caption = "Modificar Permiso"
            Frm_Mantenimiento_Permisos_Detalle.vAccion = "M"
            Frm_Mantenimiento_Permisos_Detalle.TxtNum_Permiso.Text = GridEX1.Value(GridEX1.Columns("Num_Permiso").Index)
            Frm_Mantenimiento_Permisos_Detalle.DtFecha.Value = GridEX1.Value(GridEX1.Columns("Fec_Permiso").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtCod_Tipo_Permiso.Text = GridEX1.Value(GridEX1.Columns("Cod_Tipo_Permiso").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtDes_Tipo_Permiso.Text = GridEX1.Value(GridEX1.Columns("Des_Tipo_Permiso").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtTip_TrabajadorA.Text = GridEX1.Value(GridEX1.Columns("Tip_Trabajador_Aprob").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtCod_TrabajadorA.Text = GridEX1.Value(GridEX1.Columns("Cod_Trabajador_Aprob").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtNom_TrabajadorA.Text = GridEX1.Value(GridEX1.Columns("Nombres_Aprob").Index)
            Frm_Mantenimiento_Permisos_Detalle.TxtGlosa.Text = GridEX1.Value(GridEX1.Columns("Glosa").Index)
            
            If Len(Trim(GridEX1.Value(GridEX1.Columns("Inicio_Hora").Index))) > 0 Then Frm_Mantenimiento_Permisos_Detalle.DtHor_Inicio.Hour = GridEX1.Value(GridEX1.Columns("Inicio_Hora").Index)
            If Len(Trim(GridEX1.Value(GridEX1.Columns("Inicio_Minuto").Index))) > 0 Then Frm_Mantenimiento_Permisos_Detalle.DtMin_Inicio.Minute = GridEX1.Value(GridEX1.Columns("Inicio_Minuto").Index)
            If Len(Trim(GridEX1.Value(GridEX1.Columns("Termino_Hora").Index))) > 0 Then Frm_Mantenimiento_Permisos_Detalle.DtHor_Termino.Hour = GridEX1.Value(GridEX1.Columns("Termino_Hora").Index)
            If Len(Trim(GridEX1.Value(GridEX1.Columns("Termino_Minuto").Index))) > 0 Then Frm_Mantenimiento_Permisos_Detalle.DtMin_Termino.Minute = GridEX1.Value(GridEX1.Columns("Termino_Minuto").Index)
            
            Frm_Mantenimiento_Permisos_Detalle.Valida_Flg_Hora
            Frm_Mantenimiento_Permisos_Detalle.Carga_Grilla

            Frm_Mantenimiento_Permisos_Detalle.FunctButt1.FunctionsUser = ""
            Frm_Mantenimiento_Permisos_Detalle.FunctButt2.FunctionsUser = "CANCELAR"

            Frm_Mantenimiento_Permisos_Detalle.Show 1
            Set Frm_Mantenimiento_Permisos_Detalle = Nothing
                  
    End Select
End Sub
Public Sub Buscar()
On Error GoTo Err_Buscar
    'EXEC Rh_Muestra_Permiso '','','','','','','',''
   strSQL = "EXEC Rh_Muestra_Permiso '" & TxtNum_Permiso.Text & "','" & TxtCod_Tipo_Permiso.Text & "','" & TxtTip_Trabajador.Text & "','" & TxtCod_Trabajador.Text & "','" & TxtTip_TrabajadorA.Text & "','" & TxtCod_TrabajadorA.Text & "', '" & dtpDesde.Value & "','" & dtpHasta.Value & "'"

   Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

   GridEX1.Columns("Num_Permiso").Width = 800
   GridEX1.Columns("Fec_Permiso").Width = 1100
   GridEX1.Columns("Cod_Tipo_Permiso").Width = 0
   GridEX1.Columns("Des_Tipo_Permiso").Width = 3000
   GridEX1.Columns("Tip_Trabajador_Aprob").Width = 0
   GridEX1.Columns("Cod_Trabajador_Aprob").Width = 0
   GridEX1.Columns("Cod_Codigo_Aprob").Width = 800
   GridEX1.Columns("Nombres_Aprob").Width = 2600
   GridEX1.Columns("Inicio_Hora").Width = 0
   GridEX1.Columns("Inicio_Minuto").Width = 0
   GridEX1.Columns("Inicio").Width = 800
   GridEX1.Columns("Termino_Hora").Width = 0
   GridEX1.Columns("Termino_Minuto").Width = 0
   GridEX1.Columns("Termino").Width = 800
   GridEX1.Columns("Glosa").Width = 2000
   GridEX1.Columns("Flg_Estado").Width = 1000
   GridEX1.Columns("Fec_Registro").Width = 2100
   GridEX1.Columns("Cod_Usuario").Width = 1200
   GridEX1.Columns("Cod_Equipo").Width = 1200

   GridEX1.Columns("Num_Permiso").Caption = "Permiso"
   GridEX1.Columns("Fec_Permiso").Caption = "Fec.Permiso"
   GridEX1.Columns("Des_Tipo_Permiso").Caption = "Tipo de Permiso"
   GridEX1.Columns("Cod_Codigo_Aprob").Caption = "Cod. JI"
   GridEX1.Columns("Nombres_Aprob").Caption = "Nombre JI"
   GridEX1.Columns("Inicio").Caption = "Inicio"
   GridEX1.Columns("Termino").Caption = "Termino"
   GridEX1.Columns("Glosa").Caption = "Glosa"
   GridEX1.Columns("Flg_Estado").Caption = "Estado"
   GridEX1.Columns("Fec_Registro").Caption = "Fec.Registro"
   GridEX1.Columns("Cod_Usuario").Caption = "Cod. Usuario"
   GridEX1.Columns("Cod_Equipo").Caption = "Cod. Equipo"
   
   GridEX1.Columns("Num_Permiso").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Fec_Permiso").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Des_Tipo_Permiso").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Cod_Codigo_Aprob").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Nombres_Aprob").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Inicio").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Termino").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Glosa").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Flg_Estado").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Fec_Registro").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Cod_Usuario").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Cod_Equipo").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("Num_Permiso").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Fec_Permiso").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Des_Tipo_Permiso").TextAlignment = jgexAlignLeft
   GridEX1.Columns("Cod_Codigo_Aprob").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Nombres_Aprob").TextAlignment = jgexAlignLeft
   GridEX1.Columns("Inicio").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Termino").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Glosa").TextAlignment = jgexAlignLeft
   GridEX1.Columns("Flg_Estado").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Fec_Registro").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Cod_Usuario").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Cod_Equipo").TextAlignment = jgexAlignCenter

Exit Sub
Err_Buscar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Aviso"
End Sub

Private Sub TxtCod_Tipo_Permiso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       TxtCod_Tipo_Permiso.Text = Format(TxtCod_Tipo_Permiso, "000")
       
       If Trim(Me.TxtCod_Tipo_Permiso.Text) = "" Then
          Call Me.Busca_Tipo_Permiso(3)
       Else
          Call Me.Busca_Tipo_Permiso(1)
       End If

    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Trim(Me.TxtCod_Trabajador.Text) = "" Then
          Call Me.Busca_Trabajador(3)
       Else
          Call Me.Busca_Trabajador(1)
       End If
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtCod_TrabajadorA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Trim(Me.TxtCod_TrabajadorA.Text) = "" Then
          Call Me.Busca_TrabajadorA(3)
       Else
          Call Me.Busca_TrabajadorA(1)
       End If
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtDes_Tipo_Permiso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Trim(Me.TxtDes_Tipo_Permiso.Text) = "" Then
          Call Me.Busca_Tipo_Permiso(3)
       Else
          Call Me.Busca_Tipo_Permiso(2)
       End If

    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Trim(Me.TxtNom_Trabajador.Text) = "" Then
          Call Me.Busca_Trabajador(3)
       Else
          Call Me.Busca_Trabajador(2)
       End If
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtNom_TrabajadorA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Trim(Me.TxtNom_TrabajadorA.Text) = "" Then
          Call Me.Busca_TrabajadorA(3)
       Else
          Call Me.Busca_TrabajadorA(2)
       End If
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub


Private Sub TxtNum_Permiso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       TxtNum_Permiso.Text = Format(TxtNum_Permiso, "000000")
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Trim(Me.TxtTip_Trabajador.Text) = "" Then
          Call Me.Busca_Tip_Trabajador(3)
       Else
          Call Me.Busca_Tip_Trabajador(2)
       End If
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub TxtTip_TrabajadorA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Trim(Me.TxtTip_TrabajadorA.Text) = "" Then
          Call Me.Busca_Tip_TrabajadorA(3)
       Else
          Call Me.Busca_Tip_TrabajadorA(2)
       End If
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Public Sub Busca_Trabajador(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "select (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_fabrica='" & Cod_Fabrica & "'"
                Me.TxtNom_Trabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                Dim oTipo As New frmBusqGeneral3
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) as Nombre FROM tg_operario WHERE tip_trabajador LIKE '%" & Trim(Me.TxtTip_Trabajador.Text) & "%' and (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) like '%" & TxtNom_Trabajador.Text & "%' and Cod_Fabrica ='001' and Fec_Cese is null ORDER BY Nombre"
                Else
                    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) as Nombre FROM tg_operario where tip_trabajador LIKE '%" & TxtTip_Trabajador.Text & "%' and cod_fabrica='" & Cod_Fabrica & "' and Fec_Cese is null ORDER BY Nombre"
                End If
                
                oTipo.Caption = "Buscar Trabajador"
                oTipo.Cargar_Datos
                
                oTipo.gexLista.Columns("Tipo").Width = 600
                oTipo.gexLista.Columns("Codigo").Width = 1000
                oTipo.gexLista.Columns("nombre").Width = 5000
                
                oTipo.Show 1
                If codigo <> "" Then
                   TxtTip_Trabajador.Text = codigo
                   TxtCod_Trabajador.Text = Descripcion
                   TxtNom_Trabajador.Text = TipoAdd

                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TRABAJADOR"
End Sub

Public Sub Busca_TrabajadorA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "select (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_TrabajadorA.Text & "' and cod_trabajador like '%" & TxtCod_TrabajadorA.Text & "%' and cod_fabrica='" & Cod_Fabrica & "'"
                Me.TxtNom_TrabajadorA.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                Dim oTipo As New frmBusqGeneral3
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) as Nombre FROM tg_operario WHERE tip_trabajador LIKE '%" & Trim(Me.TxtTip_TrabajadorA.Text) & "%' and (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) like '%" & TxtNom_TrabajadorA.Text & "%' and Cod_Fabrica ='001' and Fec_Cese is null ORDER BY Nombre"
                Else
                    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) as Nombre FROM tg_operario where tip_trabajador LIKE '%" & TxtTip_TrabajadorA.Text & "%' and cod_fabrica='" & Cod_Fabrica & "' and Fec_Cese is null ORDER BY Nombre"
                End If
                
                oTipo.Caption = "Buscar Trabajador"
                oTipo.Cargar_Datos
                
                oTipo.gexLista.Columns("Tipo").Width = 600
                oTipo.gexLista.Columns("Codigo").Width = 1000
                oTipo.gexLista.Columns("nombre").Width = 5000
                
                oTipo.Show 1
                If codigo <> "" Then
                   TxtTip_TrabajadorA.Text = codigo
                   TxtCod_TrabajadorA.Text = Descripcion
                   TxtNom_TrabajadorA.Text = TipoAdd

                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TRABAJADOR"
End Sub
Public Sub Busca_Tip_Trabajador(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "SELECT Tip_Planilla as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.TxtTip_Trabajador.Text) & "' and Cod_Fabrica ='" & Cod_Fabrica & "' and num_corre<>0"
                Me.TxtTip_Trabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                
                TxtCod_TrabajadorA.SelStart = 0: TxtCod_TrabajadorA.SelLength = 50: TxtCod_TrabajadorA.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripcion as 'Descripción' FROM Rh_Tipo_Planilla WHERE Tip_Planilla LIKE '%" & Trim(Me.TxtTip_Trabajador.Text) & "%'  and Cod_Fabrica ='" & Cod_Fabrica & "' and num_corre<>0 ORDER BY Tip_Planilla"
                Else
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripcion AS 'Descripción' FROM Rh_Tipo_Planilla  WHERE Cod_Fabrica ='" & Cod_Fabrica & "' and num_corre<>0 ORDER BY Tip_Planilla"
                End If
                
                oTipo.Cargar_Datos
                oTipo.DGridLista.Columns(2).Width = 3500
                oTipo.Show 1
                If codigo <> "" Then
                    Me.TxtTip_Trabajador = Trim(codigo)
                    TxtCod_Trabajador.SelStart = 0: TxtCod_Trabajador.SelLength = 50: TxtCod_Trabajador.SetFocus
                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO TRABAJADOR"
End Sub
Public Sub Busca_Tip_TrabajadorA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "SELECT Tip_Planilla as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.TxtTip_TrabajadorA.Text) & "' and Cod_Fabrica ='" & Cod_Fabrica & "' and num_corre<>0"
                Me.TxtTip_TrabajadorA.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                
                TxtCod_TrabajadorA.SelStart = 0: TxtCod_TrabajadorA.SelLength = 50: TxtCod_TrabajadorA.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripcion as 'Descripción' FROM Rh_Tipo_Planilla WHERE Tip_Planilla LIKE '%" & Trim(Me.TxtTip_TrabajadorA.Text) & "%'  and Cod_Fabrica ='" & Cod_Fabrica & "' and num_corre<>0 ORDER BY Tip_Planilla"
                Else
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripcion AS 'Descripción' FROM Rh_Tipo_Planilla  WHERE Cod_Fabrica ='" & Cod_Fabrica & "' and num_corre<>0 ORDER BY Tip_Planilla"
                End If
                
                oTipo.Cargar_Datos
                oTipo.DGridLista.Columns(2).Width = 3500
                oTipo.Show 1
                If codigo <> "" Then
                    Me.TxtTip_TrabajadorA = Trim(codigo)
                    
                    TxtCod_TrabajadorA.SelStart = 0: TxtCod_TrabajadorA.SelLength = 50: TxtCod_TrabajadorA.SetFocus
                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO TRABAJADOR"
End Sub
Public Sub Busca_Tipo_Permiso(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "SELECT Des_Tipo_Permiso as 'Descripción' FROM  Rh_Tipo_Permiso WHERE Cod_Tipo_Permiso = '" & Trim(Me.TxtCod_Tipo_Permiso.Text) & "' and Flg_Activo='S'"
                Me.TxtDes_Tipo_Permiso.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT Cod_Tipo_Permiso as 'Código', Des_Tipo_Permiso as 'Descripción' FROM Rh_Tipo_Permiso WHERE Des_Tipo_Permiso LIKE '%" & Trim(Me.TxtDes_Tipo_Permiso.Text) & "%' and Flg_Activo='S' ORDER BY Des_Tipo_Permiso"
                Else
                    oTipo.sQuery = "SELECT Cod_Tipo_Permiso as 'Código', Des_Tipo_Permiso AS 'Descripción' FROM Rh_Tipo_Permiso ORDER BY Des_Tipo_Permiso"
                End If
                
                oTipo.Cargar_Datos
                oTipo.DGridLista.Columns(2).Width = 3500
                oTipo.Show 1
                If codigo <> "" Then
                    Me.TxtCod_Tipo_Permiso = Trim(codigo)
                    Me.TxtDes_Tipo_Permiso = Trim(Descripcion)
                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PERMISO"
End Sub




