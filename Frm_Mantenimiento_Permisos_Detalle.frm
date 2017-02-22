VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Mantenimiento_Permisos_Detalle 
   Caption         =   "Mantenimiento de Permiso - Detalle"
   ClientHeight    =   5445
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9240
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5445
   ScaleWidth      =   9240
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox FrmAdicionar 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1965
      Left            =   1440
      ScaleHeight     =   1935
      ScaleWidth      =   6660
      TabIndex        =   35
      Top             =   2280
      Visible         =   0   'False
      Width           =   6690
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   1830
         Left            =   -10
         ScaleHeight     =   1800
         ScaleWidth      =   6645
         TabIndex        =   36
         Top             =   -10
         Width           =   6680
         Begin VB.TextBox TxtTip_Trabajador 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1440
            MaxLength       =   1
            TabIndex        =   42
            Top             =   495
            Width           =   420
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1905
            MaxLength       =   4
            TabIndex        =   41
            Top             =   495
            Width           =   780
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2730
            MaxLength       =   100
            TabIndex        =   40
            Top             =   495
            Width           =   3760
         End
         Begin VB.CommandButton CmdAceptarAdicionar 
            Caption         =   "&Adicionar"
            Height          =   450
            Left            =   3600
            TabIndex        =   38
            Top             =   1200
            Width           =   1400
         End
         Begin VB.CommandButton CmdCerrarAdicionar 
            Caption         =   "&Cerrar"
            Height          =   450
            Left            =   5040
            TabIndex        =   37
            Top             =   1200
            Width           =   1400
         End
         Begin VB.Label Lbl1 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   ":"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   165
            Index           =   4
            Left            =   1320
            TabIndex        =   44
            Top             =   520
            Width           =   45
         End
         Begin VB.Label Lbl1 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "INDIQUE AL TRABAJADOR"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   405
            Index           =   7
            Left            =   120
            TabIndex        =   43
            Top             =   480
            Width           =   1185
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   2
            X1              =   0
            X2              =   7280
            Y1              =   1080
            Y2              =   1080
         End
         Begin VB.Label Lbl1 
            Alignment       =   2  'Center
            Caption         =   "ADICIONAR TRABAJADOR"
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
            Left            =   20
            TabIndex        =   39
            Top             =   60
            Width           =   6690
         End
         Begin VB.Line Line1 
            BorderColor     =   &H80000011&
            Index           =   3
            X1              =   0
            X2              =   7080
            Y1              =   270
            Y2              =   270
         End
      End
   End
   Begin VB.Frame FrmHoraTermino 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   6810
      TabIndex        =   31
      Top             =   1080
      Width           =   2535
      Begin MSComCtl2.DTPicker DtHor_Termino 
         Height          =   285
         Left            =   1080
         TabIndex        =   6
         Top             =   15
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "HH"
         Format          =   101318659
         UpDown          =   -1  'True
         CurrentDate     =   43410
      End
      Begin MSComCtl2.DTPicker DtMin_Termino 
         Height          =   285
         Left            =   1800
         TabIndex        =   7
         Top             =   20
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "mm"
         Format          =   101318659
         UpDown          =   -1  'True
         CurrentDate     =   43410
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   ":"
         Height          =   195
         Index           =   13
         Left            =   985
         TabIndex        =   34
         Top             =   45
         Width           =   45
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Hora Termino"
         Height          =   195
         Index           =   12
         Left            =   0
         TabIndex        =   33
         Top             =   45
         Width           =   960
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   " :"
         Height          =   195
         Index           =   11
         Left            =   1650
         TabIndex        =   32
         Top             =   45
         Width           =   90
      End
   End
   Begin VB.Frame FrmHoraInicio 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   6810
      TabIndex        =   27
      Top             =   600
      Width           =   2535
      Begin MSComCtl2.DTPicker DtHor_Inicio 
         Height          =   285
         Left            =   1080
         TabIndex        =   4
         Top             =   20
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "HH"
         Format          =   101318659
         UpDown          =   -1  'True
         CurrentDate     =   43410
      End
      Begin MSComCtl2.DTPicker DtMin_Inicio 
         Height          =   285
         Left            =   1800
         TabIndex        =   5
         Top             =   20
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "mm"
         Format          =   101318659
         UpDown          =   -1  'True
         CurrentDate     =   43410
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   " :"
         Height          =   195
         Index           =   50
         Left            =   1650
         TabIndex        =   30
         Top             =   45
         Width           =   90
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Hora Inicio"
         Height          =   195
         Index           =   40
         Left            =   0
         TabIndex        =   29
         Top             =   45
         Width           =   765
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   ":"
         Height          =   195
         Index           =   20
         Left            =   985
         TabIndex        =   28
         Top             =   45
         Width           =   45
      End
   End
   Begin VB.TextBox TxtNum_Permiso 
      Alignment       =   2  'Center
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8160
      TabIndex        =   25
      Text            =   "000000"
      Top             =   285
      Width           =   975
   End
   Begin VB.TextBox TxtCod_Tipo_Permiso 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1560
      MaxLength       =   3
      TabIndex        =   1
      Top             =   680
      Width           =   735
   End
   Begin VB.TextBox TxtDes_Tipo_Permiso 
      Height          =   285
      Left            =   2340
      TabIndex        =   2
      Top             =   680
      Width           =   3825
   End
   Begin VB.TextBox TxtNom_TrabajadorA 
      Height          =   285
      Left            =   2850
      MaxLength       =   100
      TabIndex        =   10
      Top             =   1080
      Width           =   3760
   End
   Begin VB.TextBox TxtCod_TrabajadorA 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   2025
      MaxLength       =   4
      TabIndex        =   9
      Top             =   1080
      Width           =   780
   End
   Begin VB.TextBox TxtTip_TrabajadorA 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1560
      MaxLength       =   1
      TabIndex        =   8
      Top             =   1080
      Width           =   420
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   290
      Left            =   6240
      TabIndex        =   3
      Top             =   660
      Width           =   375
   End
   Begin VB.TextBox TxtGlosa 
      Height          =   300
      Left            =   1560
      MaxLength       =   200
      TabIndex        =   11
      Top             =   1515
      Width           =   7610
   End
   Begin MSComCtl2.DTPicker DtFecha 
      Height          =   300
      Left            =   1560
      TabIndex        =   0
      Top             =   240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   529
      _Version        =   393216
      Format          =   101318657
      CurrentDate     =   43409
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2475
      Left            =   120
      TabIndex        =   12
      Top             =   1920
      Width           =   9045
      _ExtentX        =   15954
      _ExtentY        =   4366
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      FormatStylesCount=   7
      FormatStyle(1)  =   "Frm_Mantenimiento_Permisos_Detalle.frx":0000
      FormatStyle(2)  =   "Frm_Mantenimiento_Permisos_Detalle.frx":0138
      FormatStyle(3)  =   "Frm_Mantenimiento_Permisos_Detalle.frx":01E8
      FormatStyle(4)  =   "Frm_Mantenimiento_Permisos_Detalle.frx":029C
      FormatStyle(5)  =   "Frm_Mantenimiento_Permisos_Detalle.frx":0374
      FormatStyle(6)  =   "Frm_Mantenimiento_Permisos_Detalle.frx":042C
      FormatStyle(7)  =   "Frm_Mantenimiento_Permisos_Detalle.frx":050C
      ImageCount      =   0
      PrinterProperties=   "Frm_Mantenimiento_Permisos_Detalle.frx":052C
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   480
      Left            =   120
      TabIndex        =   23
      Top             =   4755
      Width           =   2850
      _ExtentX        =   5027
      _ExtentY        =   847
      Custom          =   $"Frm_Mantenimiento_Permisos_Detalle.frx":06FC
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   450
      ControlSeparator=   10
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   480
      Left            =   6280
      TabIndex        =   24
      Top             =   4750
      Width           =   2850
      _ExtentX        =   5027
      _ExtentY        =   847
      Custom          =   $"Frm_Mantenimiento_Permisos_Detalle.frx":07AC
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   450
      ControlSeparator=   10
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   " :"
      Height          =   195
      Index           =   90
      Left            =   8010
      TabIndex        =   26
      Top             =   1110
      Width           =   90
   End
   Begin VB.Line Line1 
      Index           =   0
      X1              =   100
      X2              =   9180
      Y1              =   4560
      Y2              =   4560
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      Height          =   195
      Index           =   3
      Left            =   1440
      TabIndex        =   22
      Top             =   1535
      Width           =   75
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      Height          =   195
      Index           =   2
      Left            =   1440
      TabIndex        =   21
      Top             =   1110
      Width           =   75
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      Height          =   195
      Index           =   1
      Left            =   1440
      TabIndex        =   20
      Top             =   690
      Width           =   75
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      Height          =   195
      Index           =   0
      Left            =   1440
      TabIndex        =   19
      Top             =   285
      Width           =   75
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Fecha"
      Height          =   195
      Index           =   99
      Left            =   120
      TabIndex        =   18
      Top             =   285
      Width           =   450
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Nro Permiso :"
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
      Index           =   98
      Left            =   6960
      TabIndex        =   17
      Top             =   285
      Width           =   1155
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Tipo de Permiso"
      Height          =   195
      Index           =   30
      Left            =   120
      TabIndex        =   16
      Top             =   690
      Width           =   1140
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Hora Termino"
      Height          =   195
      Index           =   96
      Left            =   6960
      TabIndex        =   15
      Top             =   1110
      Width           =   960
   End
   Begin VB.Label Lbl1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Aprobado Jefe Inmediato"
      ForeColor       =   &H80000008&
      Height          =   555
      Index           =   88
      Left            =   120
      TabIndex        =   14
      Top             =   1000
      Width           =   1140
   End
   Begin VB.Label Lbl1 
      AutoSize        =   -1  'True
      Caption         =   "Glosa :"
      Height          =   195
      Index           =   9
      Left            =   120
      TabIndex        =   13
      Top             =   1540
      Width           =   495
   End
End
Attribute VB_Name = "Frm_Mantenimiento_Permisos_Detalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object

Public codigo As String
Public Descripcion As String, TipoAdd As String
Public Cod_Fabrica As String

Public vAccion As String
Public vok As String
Dim strSQL As String

Dim RsGrid1 As ADODB.Recordset

Private Sub CmdAceptarAdicionar_Click()
Dim i As Integer

    If Len(TxtTip_Trabajador.Text) = 1 And Len(TxtCod_Trabajador.Text) = 4 And Len(TxtNom_Trabajador.Text) > 0 Then
       strSQL = "SELECT Cod_Fabrica FROM Tg_Operario where Cod_Fabrica='" & Cod_Fabrica & "' and Tip_Trabajador='" & TxtTip_Trabajador & "' and Cod_Trabajador='" & TxtCod_Trabajador.Text & "'"
       If Len(DevuelveCampo(strSQL, cCONNECT)) > 0 Then
          
          With GridEX1
            .Redraw = False: .MoveFirst
            For i = 1 To .RowCount
                If TxtTip_Trabajador = .Value(.Columns("Tip_Trabajador").Index) And TxtCod_Trabajador = .Value(.Columns("Cod_Trabajador").Index) Then
                   MsgBox "El Trabjador ya fue Adicionado..", vbExclamation, "Aviso"
                   TxtNom_Trabajador.SelStart = 0: TxtNom_Trabajador.SelLength = 100: TxtNom_Trabajador.SetFocus
                   .Redraw = True
                   Exit Sub
                
                End If
                .MoveNext
            Next
            
            RsGrid1.AddNew
            
            RsGrid1.Fields("Cod_Fabrica").Value = "001"
            RsGrid1.Fields("Tip_Trabajador").Value = TxtTip_Trabajador.Text
            RsGrid1.Fields("Cod_Trabajador").Value = TxtCod_Trabajador.Text
            RsGrid1.Fields("Codigo").Value = TxtTip_Trabajador.Text & "-" & TxtCod_Trabajador.Text
            RsGrid1.Fields("Nombres").Value = TxtNom_Trabajador.Text
            
            RsGrid1.Update
            Set GridEX1.ADORecordset = RsGrid1
            Call Formato_Grilla
            .Redraw = True
            
          End With
          Call CmdCerrarAdicionar_Click
       Else
          MsgBox "El Trabajador no existe!!", vbExclamation, "Aviso"
       End If
    End If
End Sub

Private Sub CmdCerrarAdicionar_Click()
    FrmAdicionar.Visible = False
    FunctButt1.SetFocus
End Sub



Private Sub DtFecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then TxtCod_Tipo_Permiso.SelStart = 0: TxtCod_Tipo_Permiso.SelLength = 50: TxtCod_Tipo_Permiso.SetFocus
End Sub

Private Sub DtHor_Inicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        DtMin_Inicio.SetFocus
    End If
End Sub

Private Sub DtHor_Termino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        DtMin_Termino.SetFocus
    End If
End Sub

Private Sub DtMin_Inicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If FrmHoraTermino.Enabled = True Then DtHor_Termino.SetFocus Else TxtNom_TrabajadorA.SelStart = 0: TxtNom_TrabajadorA.SelLength = 100: TxtNom_TrabajadorA.SetFocus
    End If
End Sub

Private Sub DtMin_Termino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
       TxtNom_TrabajadorA.SelStart = 0: TxtNom_TrabajadorA.SelLength = 100: TxtNom_TrabajadorA.SetFocus
    End If
End Sub

Private Sub Form_Load()
    vok = False
    Cod_Fabrica = "001"
    
    FrmAdicionar.Top = 2280
    FrmAdicionar.Left = 1440
    FrmAdicionar.Width = 6690
    FrmAdicionar.Height = 1840
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo Error
    Select Case ActionName

        Case "ADICIONAR"
        
            TxtTip_Trabajador.Text = ""
            TxtCod_Trabajador.Text = ""
            TxtNom_Trabajador.Text = ""
            FrmAdicionar.Visible = True
            TxtNom_Trabajador.SetFocus
                    
        Case "ELIMINAR"
            If Not GridEX1.IsGroupItem(GridEX1.Row) Then
               If MsgBox("Esta Usted Seguro de Eliminar al Trabajador...", vbCritical + vbYesNo + vbDefaultButton2, "Aviso") = vbNo Then Exit Sub
                
               RsGrid1.Delete
               
               Set GridEX1.ADORecordset = RsGrid1
               Call Formato_Grilla
               
            End If
    End Select
    
    Exit Sub
Error:
    MsgBox err.Description, vbCritical, "Buscar"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "GUARDAR"
      Call Guardar_Datos
  Case "CANCELAR"
     
      Unload Me
         
End Select
End Sub
Private Sub Guardar_Datos()
On Error GoTo errx
Dim i As Integer
Dim Num_Permiso As String
Dim mRs As ADODB.Recordset

If GridEX1.RowCount = 0 Then Exit Sub

If MsgBox("Esta Usted Seguro de Continuar...", vbQuestion + vbYesNo + vbDefaultButton2, "Aviso") = vbNo Then Exit Sub

'EXEC Rh_MAN_Permiso 'A','000001','08/11/2018','001','E','0001','08','00','10','15','','SISTEMAS'
strSQL = "EXEC Rh_MAN_Permiso '" & vAccion & "', " & _
         "'" & TxtNum_Permiso & "','" & Format(DtFecha, "dd/mm/yyyy") & "','" & TxtCod_Tipo_Permiso & "'," & _
         "'" & TxtTip_TrabajadorA & "','" & TxtCod_TrabajadorA & "','" & Format(DtHor_Inicio.Hour, "00") & "'," & _
         "'" & Format(DtMin_Inicio.Minute, "00") & "','" & Format(DtHor_Termino.Hour, "00") & "','" & Format(DtMin_Termino.Minute, "00") & "'," & _
         "'" & TxtGlosa & "','" & vusu & "'"
                                    
Set mRs = GetRecordset(cCONNECT, strSQL)

If Not mRs.EOF And Not mRs.BOF Then
    Num_Permiso = mRs!Num_Permiso
    strSQL = "DELETE Rh_Permiso_Detalle WHERE Num_Permiso='" & TxtNum_Permiso & "'"
    ExecuteCommandSQL cCONNECT, strSQL
End If

With GridEX1
    .MoveFirst
    For i = 1 To .RowCount

        strSQL = "EXEC Rh_Man_Permiso_Detalle '" & vAccion & "','" & TxtNum_Permiso & "','" & Cod_Fabrica & "','" & .Value(.Columns("Tip_Trabajador").Index) & "','" & .Value(.Columns("Cod_Trabajador").Index) & "','" & vusu & "'"
        ExecuteCommandSQL cCONNECT, strSQL

        .MoveNext
    Next
End With

vok = True
MsgBox "Datos Guardados Correctamente..", vbInformation, "Aviso"

If vok = True Then Frm_Mantenimiento_Permisos.Buscar
Unload Me

Exit Sub

errx:
    MsgBox err.Description, vbCritical, "Aviso"
    Screen.MousePointer = vbDefault
End Sub

Private Sub TxtCod_Tipo_Permiso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       TxtCod_Tipo_Permiso.Text = Format(TxtCod_Tipo_Permiso, "000")
       
       If Trim(Me.TxtCod_Tipo_Permiso.Text) = "" Then
          Call Me.Busca_Tipo_Permiso(3)
       Else
          Call Me.Busca_Tipo_Permiso(1)
       End If

       Call Valida_Flg_Hora
       
       If FrmHoraInicio.Enabled = True Then
          DtHor_Inicio.SetFocus
       ElseIf FrmHoraTermino.Enabled = True Then
          DtHor_Termino.SetFocus
       End If
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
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

Public Sub Busca_TrabajadorA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "select (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_TrabajadorA.Text & "' and cod_trabajador like '%" & TxtCod_TrabajadorA.Text & "%' and cod_fabrica='" & Cod_Fabrica & "'"
                Me.TxtNom_TrabajadorA.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                
                TxtGlosa.SelStart = 0: TxtGlosa.SelLength = 50: TxtGlosa.SetFocus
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
                   TxtGlosa.SelStart = 0: TxtGlosa.SelLength = 100: TxtGlosa.SetFocus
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
Public Sub Busca_Trabajador(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                strSQL = "select (LTRIM(RTRIM(apellido_paterno))+' '+LTRIM(RTRIM(apellido_materno))+' '+LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_fabrica='" & Cod_Fabrica & "'"
                Me.TxtNom_Trabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                
                CmdAceptarAdicionar.SetFocus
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
                   
                   CmdAceptarAdicionar.SetFocus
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
       
       Call Valida_Flg_Hora
       
       If FrmHoraInicio.Enabled = True Then
          DtHor_Inicio.SetFocus
       ElseIf FrmHoraTermino.Enabled = True Then
          DtHor_Termino.SetFocus
       End If
    Else
       KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub
Public Sub Valida_Flg_Hora()
       If Len(TxtCod_Tipo_Permiso) > 0 Then
          strSQL = "SELECT Flg_HoraInicio FROM  Rh_Tipo_Permiso WHERE Cod_Tipo_Permiso = '" & Trim(Me.TxtCod_Tipo_Permiso.Text) & "'"
          If Trim(DevuelveCampo(strSQL, cCONNECT)) = "S" Then
             FrmHoraInicio.Enabled = True
             DtHor_Inicio.Enabled = True
             DtMin_Inicio.Enabled = True
          Else
             FrmHoraInicio.Enabled = False
             DtHor_Inicio.Enabled = False
             DtMin_Inicio.Enabled = False
             
             DtHor_Inicio.Hour = "00"
             DtMin_Inicio.Minute = "00"
          End If

          strSQL = "SELECT Flg_HoraTermino FROM  Rh_Tipo_Permiso WHERE Cod_Tipo_Permiso = '" & Trim(Me.TxtCod_Tipo_Permiso.Text) & "'"
          If Trim(DevuelveCampo(strSQL, cCONNECT)) = "S" Then
             FrmHoraTermino.Enabled = True
             DtHor_Termino.Enabled = True
             DtMin_Termino.Enabled = True
          Else
             FrmHoraTermino.Enabled = False
             DtHor_Termino.Enabled = False
             DtMin_Termino.Enabled = False
             
             DtHor_Termino.Hour = "00"
             DtMin_Termino.Minute = "00"
          End If
       End If
End Sub

Private Sub TxtGlosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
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
Public Sub Carga_Grilla()

On Error GoTo hand
Dim SQL As String

SQL = "EXEC Rh_Muestra_Permiso_Det '" & TxtNum_Permiso & "'"

Set RsGrid1 = New ADODB.Recordset
RsGrid1.CursorLocation = adUseClient
Set RsGrid1 = CargarRecordSetDesconectado(SQL, cCONNECT)

Set GridEX1.ADORecordset = RsGrid1

Call Formato_Grilla

Exit Sub
Resume

hand:
ErrorHandler err, "Cargar Grilla"

End Sub

Private Sub Formato_Grilla()

On Error GoTo hand
Dim x As Integer

With GridEX1

    For x = 1 To .Columns.Count
        With .Columns(x)
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
    Next
    .Height = 2340
    .Columns("Cod_Fabrica").Width = 0
    .Columns("Tip_Trabajador").Width = 0
    .Columns("Cod_Trabajador").Width = 0
    .Columns("Codigo").Width = 1100
    .Columns("Nombres").Width = 7890

    .Columns("Nombres").TextAlignment = jgexAlignLeft
    
End With

Exit Sub
Resume

hand:
ErrorHandler err, "Cargar Grilla"

End Sub
