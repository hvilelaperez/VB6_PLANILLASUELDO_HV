VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.ocx"
Begin VB.Form FrmMadreGestante 
   Caption         =   "Madres Gestantes"
   ClientHeight    =   8505
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9615
   LinkTopic       =   "Form1"
   ScaleHeight     =   8505
   ScaleWidth      =   9615
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   1215
      Left            =   8160
      TabIndex        =   21
      Top             =   5535
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      Height          =   1995
      Left            =   75
      TabIndex        =   0
      Top             =   -15
      Width           =   7980
      Begin VB.Frame frame_SubsidioMaternidad 
         Caption         =   " .. Datos Adicionales .."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   930
         Left            =   0
         TabIndex        =   7
         Top             =   1020
         Width           =   7980
         Begin MSComCtl2.DTPicker dt_fec_inicia_ges 
            Height          =   330
            Left            =   2535
            TabIndex        =   8
            Top             =   300
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   582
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
            Format          =   96468993
            CurrentDate     =   42692
         End
         Begin MSComCtl2.DTPicker dt_fec_fin_ges 
            Height          =   330
            Left            =   6420
            TabIndex        =   9
            Top             =   315
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   582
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
            Format          =   96468993
            CurrentDate     =   42692
         End
         Begin VB.Label Label20 
            Caption         =   "Fecha Inicio de Gestación : "
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   120
            TabIndex        =   11
            Top             =   360
            Width           =   2415
         End
         Begin VB.Label label666 
            Caption         =   "Fecha Probable de Parto : "
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   4155
            TabIndex        =   10
            Top             =   360
            Width           =   2415
         End
      End
      Begin VB.TextBox txt_trabajador 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1905
         TabIndex        =   5
         Top             =   705
         Width           =   5925
      End
      Begin VB.TextBox txt_ape_materno 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5085
         TabIndex        =   4
         Top             =   345
         Width           =   2280
      End
      Begin VB.CommandButton cmd_buscar_trabajador 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7395
         Picture         =   "FrmMadreGestante.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   345
         Width           =   420
      End
      Begin VB.TextBox txt_ape_paterno 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2835
         TabIndex        =   2
         Top             =   345
         Width           =   2190
      End
      Begin VB.TextBox txt_id_trabajador 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1905
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   345
         Width           =   885
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Materno"
         Height          =   195
         Left            =   5295
         TabIndex        =   20
         Top             =   120
         Width           =   1185
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Apellido Paterno"
         Height          =   195
         Left            =   3090
         TabIndex        =   19
         Top             =   120
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Código Trabajador : "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   90
         TabIndex        =   6
         Top             =   375
         Width           =   1755
      End
   End
   Begin VB.CommandButton cmd_salir 
      Caption         =   "Salir"
      Height          =   1215
      Left            =   8160
      TabIndex        =   18
      Top             =   7035
      Width           =   1395
   End
   Begin VB.CommandButton cmd_exporta 
      Caption         =   "Exportar a Excel"
      Height          =   1185
      Left            =   8160
      TabIndex        =   17
      Top             =   4215
      Width           =   1395
   End
   Begin VB.CommandButton cnd_anular 
      Caption         =   "Anular"
      Height          =   1170
      Left            =   8160
      TabIndex        =   16
      Top             =   3000
      Width           =   1395
   End
   Begin VB.CommandButton cmd_modificar 
      Caption         =   "Actualizar"
      Height          =   1185
      Left            =   8160
      TabIndex        =   15
      Top             =   1680
      Width           =   1395
   End
   Begin VB.CommandButton cmd_nuevo 
      Caption         =   "Nuevo"
      Height          =   1140
      Left            =   8160
      TabIndex        =   14
      Top             =   435
      Width           =   1395
   End
   Begin VB.Frame Frame2 
      Height          =   6435
      Left            =   90
      TabIndex        =   12
      Top             =   1890
      Width           =   7980
      Begin MSFlexGridLib.MSFlexGrid Grid 
         Height          =   6075
         Left            =   90
         TabIndex        =   13
         Top             =   180
         Width           =   7755
         _ExtentX        =   13679
         _ExtentY        =   10716
         _Version        =   393216
         Rows            =   1
         Cols            =   4
         FixedCols       =   0
         FocusRect       =   0
         BorderStyle     =   0
         FormatString    =   $"FrmMadreGestante.frx":0102
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9075
      Top             =   5835
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMadreGestante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Dim nuevo As Byte
Dim o_Excel     As Object
Dim Fila        As Integer
Dim Columna     As Integer

Private Sub cmd_buscar_trabajador_Click()

Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset
Dim tipo_trabajador As String

Set oTipo.oPARENT = Me

oTipo.sQuery = "select (Tip_Trabajador + '-' + cod_trabajador) as Codigo, " _
    & " (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre" _
    & " from tg_operario" _
    & " where apellido_paterno  like '%" & Me.txt_ape_paterno.Text & "%'" _
    & " AND apellido_materno  like '%" & Me.txt_ape_materno.Text & "%'"

oTipo.Caption = "BUSQUEDA DE TRABAJADOR"
oTipo.Cargar_Datos

oTipo.DGridLista.Columns("Codigo").Width = 1000
oTipo.DGridLista.Columns("nombre").Width = 5000

If oTipo.DGridLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("codigo").Index)
    Descripcion = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("nombre").Index)
End If

If Len(Trim((Codigo))) > 0 Then
    tipo_trabajador = Left(Trim(Codigo), 1)
    Me.txt_id_trabajador.Text = Codigo
    Me.txt_trabajador.Text = Descripcion
    Codigo = "": Descripcion = ""
Else
    Me.txt_id_trabajador.Text = ""
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing

If cmd_nuevo.Caption = "Grabar" Then Des_Bloquear (True)

End Sub

Private Sub cmd_exporta_Click()

Dim rs As New ADODB.Recordset
Dim misql As String

Set o_Excel = CreateObject("Excel.Application")

misql = "select (t.Tip_Trabajador + '-' + t.Cod_Trabajador) AS Codigo " _
        & ",(t.Apellido_Paterno + ' ' + t.Apellido_Materno + ' ' + t.Nombre_Trabajador) as Trabajador" _
        & ",'GESTACION' AS Des_Subsidio" _
        & ",COALESCE(s.fecha_inicio_gestacion,'01/01/1900') AS  fecha_inicio_gestacion" _
        & ",COALESCE(s.fecha_fin_gestacion,'01/01/1900') AS fecha_fin_gestacion" _
        & ",a.RH_Des_Area AS area" _
        & ",DBO.RH_MUESTRA_ESTABLECIMIENTO_TRABAJADOR(t.TIP_TRABAJADOR,t.COD_TRABAJADOR,'001') AS ESTABLECIMIENTO" _
        & " from RH_MADRE_GESTANTE s" _
        & " INNER JOIN TG_OPERARIO t ON s.Cod_Trabajador = t.Cod_Trabajador and s.Tip_Trabajador = t.Tip_Trabajador" _
        & " LEFT JOIN  RH_CAP_AREA a ON t.RH_Cod_Area = a.RH_Cod_Area" _
        & " WHERE s.estado = 0" _
        
Set rs = New ADODB.Recordset
rs.CursorLocation = adUseClient
rs.Open misql, cCONNECT, adOpenDynamic, adLockOptimistic

o_Excel.Workbooks.Open vRuta & "\RPT_MADRES_GESTANTES_SUBSIDIO"

If InStr(cCONNECT, "PRECOTEX") > 0 Then
    o_Excel.ActiveWorkbook.Sheets(2).Select
End If
If InStr(cCONNECT, "ONLY") > 0 Then
    o_Excel.ActiveWorkbook.Sheets(1).Select
End If
If InStr(cCONNECT, "SMART") > 0 Then
    o_Excel.ActiveWorkbook.Sheets(3).Select
End If
If InStr(cCONNECT, "VYD") > 0 Then
    o_Excel.ActiveWorkbook.Sheets(4).Select
End If

Fila = 5

If rs.RecordCount > 0 Then

    rs.MoveFirst
    While rs.EOF = False
        o_Excel.cells(Fila, 1) = Trim(rs("Codigo").Value)
        o_Excel.cells(Fila, 2) = Trim(rs("Trabajador").Value)
        o_Excel.cells(Fila, 3) = Trim(rs("Des_Subsidio").Value)
        If Year(CDate(rs("fecha_inicio_gestacion").Value)) <> 1900 Then
            o_Excel.cells(Fila, 4) = "'" & Format(rs("fecha_inicio_gestacion").Value, "dd-mm-yyyy")
        Else
            o_Excel.cells(Fila, 4) = ""
        End If
        If Year(CDate(rs("fecha_fin_gestacion").Value)) <> 1900 Then
            o_Excel.cells(Fila, 5) = "'" & Format(rs("fecha_fin_gestacion").Value, "dd-mm-yyyy")
        Else
            o_Excel.cells(Fila, 5) = ""
        End If
    
        o_Excel.cells(Fila, 6) = Trim(rs("area").Value)
        o_Excel.cells(Fila, 7) = Trim(rs("ESTABLECIMIENTO").Value)
        rs.MoveNext
        Fila = Fila + 1
    Wend
End If

o_Excel.Range("A5:G" & Trim(Str(Val(Fila - 1))) & "").Borders.LineStyle = 1

o_Excel.Visible = True
Set rs = Nothing
Set o_Excel = Nothing

End Sub

Private Sub cmd_modificar_Click()

Dim misql As String
Dim codigo_gestante As String
Dim rs_gestante As ADODB.Recordset

On Error GoTo Gestante

If Len(Trim(Me.txt_trabajador.Text)) = 0 Then
    MsgBox " Seleccione un trabajador  ", vbCritical, ""
    If Grid.Rows > 1 Then Grid.SetFocus
    nuevo = 0
    Exit Sub
End If

If Grid.Rows > 1 Then
    If nuevo = 0 Then
        misql = "UPDATE rh_madre_gestante SET fecha_inicio_gestacion = '" & Format(Me.dt_fec_inicia_ges.Value, "dd-mm-yyyy") & "'," & _
            " fecha_fin_gestacion ='" & Format(Me.dt_fec_fin_ges.Value, "dd-mm-yyyy") & "'" & _
            " WHERE Cod_Trabajador = '" & Mid(Trim(Me.txt_id_trabajador.Text), 3) & "'" & _
            " AND Tip_Trabajador ='" & Left(Trim(Me.txt_id_trabajador.Text), 1) & "'"
        Call ExecuteSQL(cCONNECT, misql)
    End If
End If


''''If Grid.Rows > 1 Then
''''    If nuevo = 1 Then
''''        Set rs_gestante = New ADODB.Recordset
''''        rs_gestante.CursorLocation = adUseClient
''''        rs_gestante.Open "select count(Cod_Madre_Gestante) as nro from rh_madre_gestante ", cCONNECT, adOpenStatic, adLockOptimistic
''''
''''        codigo_gestante = Format(rs_gestante("nro") + 1, "0000000000")
''''        Set rs_gestante = Nothing
''''
''''        misql = "INSERT INTO rh_madre_gestante(Cod_Madre_Gestante,Cod_Trabajador,Tip_Trabajador,fecha_inicio_gestacion,fecha_fin_gestacion,estado)" _
''''            & " VALUES('" & codigo_gestante & "','" & _
''''                Mid(Trim(txt_id_trabajador.Text), 3) & "','" & _
''''                Left(Trim(txt_id_trabajador.Text), 1) & "','" & _
''''                Format(Me.dt_fec_inicia_ges.Value, "dd-mm-yyyy") & "','" & _
''''                Format(Me.dt_fec_fin_ges.Value, "dd-mm-yyyy") & "',0)"
''''        Call ExecuteSQL(cCONNECT, misql)
''''    End If
''''End If

MsgBox "Registro Actualizado !!!", vbInformation, ""

nuevo = 0
Call Form_Activate

Exit Sub
Gestante:
    MsgBox "Ocurrio un Error Inesperado , Vuelva ha Intentarlo", vbCritical, ""

End Sub

Private Sub cmd_nuevo_Click()
Dim misql As String
Dim codigo_gestante As String
Dim rs_gestante As ADODB.Recordset
Dim cod As String
On Error GoTo Gestante


 If cmd_nuevo.Caption = "Nuevo" Then
    cmd_nuevo.Caption = "Grabar"
        '============================
        '========= NUEVO ============
        cmd_modificar.Enabled = False
        cnd_anular.Enabled = False
        cmd_exporta.Enabled = False
        CmdCancelar.Enabled = True
        
        nuevo = 1
        edita = 0
        
        Me.txt_id_trabajador.Text = ""
        Me.txt_ape_materno.Text = ""
        Me.txt_ape_paterno.Text = ""
        Me.txt_trabajador.Text = ""
        Me.dt_fec_fin_ges.Value = Now
        Me.dt_fec_inicia_ges.Value = Now
        
        Call Des_Bloquear(True)
        
        Me.txt_id_trabajador.SetFocus
  Else
  
  
        '===============================================
        '============== VALIDANDO CONTROLES ============
        
           If Trim(txt_id_trabajador.Text) = "" Then
                MsgBox "No Ingreso el Codigo  !!!!" & vbLf & "Verifique la Información a Grabar", vbCritical, "Error"
                txt_id_trabajador.SetFocus
                Exit Sub
           End If
    
          
          If Trim(Me.txt_trabajador.Text) = "" Then
                MsgBox "No Ingreso el Trabajador  !!!!" & vbLf & "Verifique la Información a Grabar", vbCritical, "Error"
                txt_ape_paterno.SetFocus
                Exit Sub
          End If
  
  
        '============================
        '========= GRABAR ===========
        
        cod = DevuelveCampo("SELECT Cod_Trabajador From rh_madre_gestante Where Cod_Trabajador='" & Mid(Trim(txt_id_trabajador.Text), 3, Len(Trim(txt_id_trabajador.Text))) & "' AND Tip_Trabajador='" & Left(Trim(txt_id_trabajador.Text), 1) & "' AND estado='0'", cCONNECT)
        If Trim(cod) <> "" Then
            MsgBox "Trabajador ya Existe !!!!" & vbLf & "Si desea Cambiar la Información, Pulse Actualizar", vbCritical, "Error"
           
        Else
                
            If nuevo = 1 Then
                Set rs_gestante = New ADODB.Recordset
                rs_gestante.CursorLocation = adUseClient
                rs_gestante.Open "select count(Cod_Madre_Gestante) as nro from rh_madre_gestante ", cCONNECT, adOpenStatic, adLockOptimistic
                            
                codigo_gestante = Format(rs_gestante("nro") + 1, "0000000000")
                Set rs_gestante = Nothing
            
                misql = "INSERT INTO rh_madre_gestante(Cod_Madre_Gestante,Cod_Trabajador,Tip_Trabajador,fecha_inicio_gestacion,fecha_fin_gestacion,estado)" _
                    & " VALUES('" & codigo_gestante & "','" & _
                        Mid(Trim(txt_id_trabajador.Text), 3) & "','" & _
                        Left(Trim(txt_id_trabajador.Text), 1) & "','" & _
                        Format(Me.dt_fec_inicia_ges.Value, "dd-mm-yyyy") & "','" & _
                        Format(Me.dt_fec_fin_ges.Value, "dd-mm-yyyy") & "',0)"
                Call ExecuteSQL(cCONNECT, misql)
                MsgBox "Registro se Grabo !!!", vbInformation, ""
            End If
        End If
        
        cmd_nuevo.Caption = "Nuevo"
        cmd_modificar.Enabled = True
        cnd_anular.Enabled = True
        cmd_exporta.Enabled = True
        CmdCancelar.Enabled = False
        
        Me.txt_id_trabajador.Text = ""
        Me.txt_ape_materno.Text = ""
        Me.txt_ape_paterno.Text = ""
        Me.txt_trabajador.Text = ""
        Me.dt_fec_fin_ges.Value = Now
        Me.dt_fec_inicia_ges.Value = Now
                
        nuevo = 0
        Call Form_Activate
        
  End If
  
Exit Sub
Gestante:
    MsgBox "Ocurrio un Error Inesperado , Vuelva ha Intentarlo", vbCritical, ""

End Sub

Private Sub cmd_salir_Click()
Unload Me
End Sub

Private Sub cmdCancelar_Click()
        cmd_nuevo.Caption = "Nuevo"
        cmd_modificar.Enabled = True
        cnd_anular.Enabled = True
        cmd_exporta.Enabled = True
        
        Me.txt_id_trabajador.Text = ""
        Me.txt_ape_materno.Text = ""
        Me.txt_ape_paterno.Text = ""
        Me.txt_trabajador.Text = ""
        Me.dt_fec_fin_ges.Value = Now
        Me.dt_fec_inicia_ges.Value = Now
                
        nuevo = 0
        Call Form_Activate
        
        Call Des_Bloquear(False)
        
        cmd_nuevo.SetFocus
End Sub

Private Sub cnd_anular_Click()

If Grid.Rows > 1 Then
    If MsgBox("Esta seguro de Anular el registro seleccionado ?", vbQuestion + vbYesNo, "") = vbYes Then
        misql = "UPDATE rh_madre_gestante SET estado = 1 " & _
        " WHERE Cod_Trabajador = '" & Mid(Trim(Me.txt_id_trabajador.Text), 3) & "'" & _
        " AND Tip_Trabajador ='" & Left(Trim(Me.txt_id_trabajador.Text), 1) & "'"
        Call ExecuteSQL(cCONNECT, misql)
    End If
End If

Call Form_Activate

End Sub

Private Sub dt_fec_fin_ges_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
     cmd_nuevo.SetFocus
End If
End Sub

Private Sub dt_fec_inicia_ges_Change()
Me.dt_fec_fin_ges.Value = Me.dt_fec_inicia_ges.Value + 270

End Sub

Private Sub dt_fec_inicia_ges_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    dt_fec_fin_ges.SetFocus
End If
End Sub

Private Sub Form_Activate()

Dim rs As New ADODB.Recordset
Dim misql As String

misql = "select (t.Tip_Trabajador + '-' + t.Cod_Trabajador) AS Codigo " _
        & ",(t.Apellido_Paterno + ' ' + t.Apellido_Materno + ' ' + t.Nombre_Trabajador) as Trabajador" _
        & ",COALESCE(s.fecha_inicio_gestacion,'01/01/1900') AS  fecha_inicio_gestacion" _
        & ",COALESCE(s.fecha_fin_gestacion,'01/01/1900') AS fecha_fin_gestacion" _
        & " FROM RH_MADRE_GESTANTE s" _
        & " INNER JOIN TG_OPERARIO t ON s.Cod_Trabajador = t.Cod_Trabajador and s.Tip_Trabajador = t.Tip_Trabajador" _
        & " WHERE s.estado = 0 ORDER BY Trabajador"
        
        
Set rs = New ADODB.Recordset
rs.CursorLocation = adUseClient
rs.Open misql, cCONNECT, adOpenDynamic, adLockOptimistic
Grid.Rows = 1
If rs.RecordCount > 0 Then
    rs.MoveFirst
'    Grid.Rows = 1
    While rs.EOF = False
        Grid.AddItem rs("Codigo").Value & vbTab & _
                    rs("Trabajador").Value & vbTab & _
                    Format(rs("fecha_inicio_gestacion").Value, "dd-mm-yyyy") & vbTab & _
                    Format(rs("fecha_fin_gestacion").Value, "dd-mm-yyyy")
        rs.MoveNext
    Wend
End If

Call Des_Bloquear(False)

End Sub

Private Sub Grid_RowColChange()

If Grid.Rows > 1 Then
    Me.txt_id_trabajador.Text = Grid.TextMatrix(Grid.RowSel, 0)
    Me.txt_trabajador.Text = Trim(Grid.TextMatrix(Grid.RowSel, 1))
    Me.dt_fec_inicia_ges.Value = CDate(Grid.TextMatrix(Grid.RowSel, 2))
    Me.dt_fec_fin_ges.Value = CDate(Grid.TextMatrix(Grid.RowSel, 3))
    
End If

End Sub
Private Sub txt_ape_materno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmd_buscar_trabajador.SetFocus
    End If
End Sub

Private Sub txt_ape_paterno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txt_ape_materno.SetFocus
    End If
End Sub

Private Sub txt_id_trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txt_ape_paterno.SetFocus
    End If
End Sub

Public Sub Des_Bloquear(ByVal Valor As Boolean)
        Me.txt_id_trabajador.Enabled = Valor
        Me.txt_ape_materno.Enabled = Valor
        Me.txt_ape_paterno.Enabled = Valor
        Me.txt_trabajador.Enabled = Valor
        cmd_buscar_trabajador.Enabled = Valor
End Sub
