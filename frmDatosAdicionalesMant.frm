VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDatosAdicionalesMant 
   ClientHeight    =   2670
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6210
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   2670
   ScaleWidth      =   6210
   StartUpPosition =   1  'CenterOwner
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   285
      Left            =   1200
      TabIndex        =   8
      Top             =   1560
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   503
      _Version        =   393216
      Format          =   60751873
      CurrentDate     =   40742
   End
   Begin VB.TextBox txtDesEPS 
      Height          =   285
      Left            =   1635
      TabIndex        =   7
      Top             =   1200
      Width           =   4455
   End
   Begin VB.TextBox txtCodEPS 
      Height          =   285
      Left            =   1200
      MaxLength       =   2
      TabIndex        =   6
      Top             =   1200
      Width           =   375
   End
   Begin VB.TextBox txtDesIndicador 
      Height          =   285
      Left            =   1635
      TabIndex        =   3
      Top             =   480
      Width           =   4455
   End
   Begin VB.TextBox txtCodIndicador 
      Height          =   285
      Left            =   1200
      MaxLength       =   2
      TabIndex        =   2
      Top             =   480
      Width           =   375
   End
   Begin VB.TextBox txtDesRegistro 
      Height          =   285
      Left            =   1635
      TabIndex        =   1
      Top             =   120
      Width           =   4455
   End
   Begin VB.TextBox txtTipRegistro 
      Height          =   285
      Left            =   1200
      MaxLength       =   2
      TabIndex        =   0
      Top             =   120
      Width           =   375
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   1920
      TabIndex        =   11
      Top             =   2040
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmDatosAdicionalesMant.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   285
      Left            =   4440
      TabIndex        =   9
      Top             =   1560
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   503
      _Version        =   393216
      CheckBox        =   -1  'True
      Format          =   60751873
      CurrentDate     =   40742
   End
   Begin VB.TextBox txtAFP_Cod 
      Height          =   285
      Left            =   1200
      MaxLength       =   2
      TabIndex        =   4
      Top             =   840
      Width           =   375
   End
   Begin VB.TextBox txtAFP_Des 
      Height          =   285
      Left            =   1635
      TabIndex        =   5
      Top             =   840
      Width           =   4455
   End
   Begin VB.Label Label5 
      Caption         =   "Fecha Fin"
      Height          =   180
      Left            =   3600
      TabIndex        =   15
      Top             =   1605
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Fecha Inicio"
      Height          =   180
      Left            =   120
      TabIndex        =   14
      Top             =   1605
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "EPS"
      Height          =   180
      Left            =   120
      TabIndex        =   13
      Top             =   1230
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Indicador"
      Height          =   180
      Left            =   120
      TabIndex        =   12
      Top             =   530
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Tipo Registro"
      Height          =   180
      Left            =   120
      TabIndex        =   10
      Top             =   150
      Width           =   975
   End
   Begin VB.Label Label6 
      Caption         =   "Cod. AFP"
      Height          =   180
      Left            =   120
      TabIndex        =   16
      Top             =   870
      Width           =   975
   End
End
Attribute VB_Name = "frmDatosAdicionalesMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Paccion, Pfabrica2, Ptiptra2, Pcodtra2 As String
Public CODIGO As String
Public DESCRIPCION As String
Dim antes1 As Integer
Dim antes2 As Integer
Dim strSQL As String

Private Sub Form_Load()
'    If Fecini <> "" Then
'        DTPicker1.Value = Format(Fecini, "dd/mm/yyyy")
'    Else
'        DTPicker1.Value = Date
'    End If
'
'    If Fecfin <> "" Then
'        DTPicker2.Value = Format(Fecini, "dd/mm/yyyy")
'    Else
'        DTPicker2.Value = Date
'    End If
End Sub

Public Sub BUSCA_REGISTRO(Tipo As Integer)
On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
   
'    If Trim(txtTipRegistro.Text) <> "" Then
'         antes1 = CInt(Trim(txtTipRegistro.Text))
'    End If
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion AS 'Descripción' FROM dbo.Tg_Tipos_Tabla_Detalle WHERE Cod_Tipo_Tabla='009' AND Codigo='" & txtTipRegistro.Text & "'"
                    Me.txtDesRegistro.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    If Me.txtDesRegistro.Text = "" Then
                       Set oTipo.oparent = Me
                    
                        oTipo.sQuery = "SELECT codigo as 'Código', Descripcion AS 'Descripción' FROM dbo.Tg_Tipos_Tabla_Detalle WHERE Cod_Tipo_Tabla='009' order by codigo asc"
                        oTipo.Cargar_Datos
                        oTipo.Show 1
                        If CODIGO <> "" Then
                            Me.txtTipRegistro = Trim(CODIGO)
                        End If
                        If DESCRIPCION <> "" Then
                            Me.txtDesRegistro = Trim(DESCRIPCION)
                        End If
                        
                        Set oTipo = Nothing
                        Set Rs = Nothing
                    End If
                    
        Case 2:
                    Set oTipo.oparent = Me
                    
                    oTipo.sQuery = "SELECT codigo as 'Código', Descripcion AS 'Descripción' FROM dbo.Tg_Tipos_Tabla_Detalle WHERE Cod_Tipo_Tabla='009' order by codigo asc"
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If CODIGO <> "" Then
                        Me.txtTipRegistro = Trim(CODIGO)
                    End If
                    If DESCRIPCION <> "" Then
                        Me.txtDesRegistro = Trim(DESCRIPCION)
                    End If
                    
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    
    End Select
    If Trim(txtTipRegistro) <> "" Then
        If CInt(txtTipRegistro) = 2 Or CInt(txtTipRegistro) = 3 Or CInt(txtTipRegistro) = 4 Or CInt(txtTipRegistro) = 5 Then
           
                'If antes1 <> CInt(Trim(txtTipRegistro.Text)) Then
                    txtCodIndicador.Text = ""
                    txtDesIndicador.Text = ""
                    txtCodEPS.Text = ""
                    txtDesEPS.Text = ""
                'End If
           
            
            
            txtCodIndicador.Enabled = True
            txtDesIndicador.Enabled = True
            txtCodEPS.Enabled = True
            txtDesEPS.Enabled = True
                
            If CInt(txtTipRegistro) = 3 Then
                txtCodEPS.Enabled = True
                txtDesEPS.Enabled = True
            Else
                txtCodEPS.Enabled = False
                txtDesEPS.Enabled = False
            End If
            
            If CInt(txtTipRegistro) = 4 Then
                txtAFP_Cod.Enabled = True
                txtAFP_Des.Enabled = True
            Else
                txtAFP_Cod.Enabled = False
                txtAFP_Des.Enabled = False
            End If
            
            If Paccion = "I" Then
                txtCodIndicador.SetFocus
            End If
        Else
            txtCodIndicador.Text = ""
            txtDesIndicador.Text = ""
            txtCodEPS.Text = ""
            txtDesEPS.Text = ""
            
            txtCodIndicador.Enabled = False
            txtDesIndicador.Enabled = False
            txtCodEPS.Enabled = False
            txtDesEPS.Enabled = False
            
            If Paccion = "I" Then
                DTPicker2.SetFocus
            Else
                FunctButt3.SetFocus
            End If
        End If
    Else
        txtTipRegistro.SetFocus
    End If
    
    CODIGO = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO REGISTRO"
End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  On Error GoTo Salvar_DatosErr
  Dim vAFP As String
  
  Select Case ActionName
        Case "ACEPTAR"
            If txtAFP_Cod.Visible = True Then
                vAFP = Trim(txtAFP_Cod.Text)
            Else
                vAFP = ""
            End If
            If DTPicker2.Value <> Nulo Then
                If CInt(DTPicker2 - DTPicker1) >= 0 Then
                    If Paccion = "I" Then
                        ExecuteCommandSQL cCONNECT, "RH_MAN_TG_OPERARIO_PERIODOS " & Paccion & ",'" & Pfabrica2 & "','" & Trim(Ptiptra2) & "','" & Trim(Pcodtra2) & "','" & Trim(txtTipRegistro.Text) & "','" & Trim(txtCodIndicador.Text) & "','" & DTPicker1.Value & "','" & DTPicker2.Value & "','" & Trim(txtCodEPS.Text) & "','" & vAFP & "','S','" & vusu & "','" & ComputerName & "'"
  
                         Screen.MousePointer = vbDefault
                         MsgBox "Registro Insertado.", vbInformation, "Mensaje"
                    Else
                         ExecuteCommandSQL cCONNECT, "RH_MAN_TG_OPERARIO_PERIODOS " & Paccion & ",'" & Pfabrica2 & "','" & Trim(Ptiptra2) & "','" & Trim(Pcodtra2) & "','" & Trim(txtTipRegistro.Text) & "','" & Trim(txtCodIndicador.Text) & "','" & DTPicker1.Value & "','" & DTPicker2.Value & "','" & Trim(txtCodEPS.Text) & "','" & vAFP & "','S','" & vusu & "','" & ComputerName & "'"
                         Screen.MousePointer = vbDefault
                         MsgBox "Registro Actualizado.", vbInformation, "Mensaje"
                    End If
                Else
                    MsgBox "La fecha final no debe ser menor a la fecha inicial", vbInformation
                    Exit Sub
                End If
            Else
                If Paccion = "I" Then
                     ExecuteCommandSQL cCONNECT, "RH_MAN_TG_OPERARIO_PERIODOS " & Paccion & ",'" & Pfabrica2 & "','" & Trim(Ptiptra2) & "','" & Trim(Pcodtra2) & "','" & Trim(txtTipRegistro.Text) & "','" & Trim(txtCodIndicador.Text) & "','" & DTPicker1.Value & "',null,'" & Trim(txtCodEPS.Text) & "','" & vAFP & "','S','" & vusu & "','" & ComputerName & "'"
                     Screen.MousePointer = vbDefault
                     MsgBox "Registro Insertado.", vbInformation, "Mensaje"
                Else
                     ExecuteCommandSQL cCONNECT, "RH_MAN_TG_OPERARIO_PERIODOS " & Paccion & ",'" & Pfabrica2 & "','" & Trim(Ptiptra2) & "','" & Trim(Pcodtra2) & "','" & Trim(txtTipRegistro.Text) & "','" & Trim(txtCodIndicador.Text) & "','" & DTPicker1.Value & "',null,'" & Trim(txtCodEPS.Text) & "','" & vAFP & "','S','" & vusu & "','" & ComputerName & "'"
                     Screen.MousePointer = vbDefault
                     MsgBox "Registro Actualizado.", vbInformation, "Mensaje"
                End If
            End If
            frmDatosAdicionales.CargaDatos
            Unload Me
        Case "CANCELAR"
            Unload Me
   End Select
   Exit Sub
Salvar_DatosErr:
Screen.MousePointer = vbDefault
ErrorHandler Err, "Guardar datos"
End Sub

Private Sub txtCodEps_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtTipRegistro.Text) <> "" Then
            If Trim(Me.txtCodEPS.Text) = "" Then
            Call Me.BUSCA_EPS(2)
            Else
                Call Me.BUSCA_EPS(1)
            End If
        Else
            MsgBox "Debe ingresar el tipo de registro", vbInformation
        End If
        
    Else
        'Call SoloNumeros(Me.txtCodEPS, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub txtAFP_Cod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtTipRegistro.Text) <> "" Then
            If Trim(Me.txtAFP_Cod.Text) = "" Then
                Call Me.BUSCA_AFP(2)
            Else
                Call Me.BUSCA_AFP(2)
            End If
        Else
            MsgBox "Debe ingresar el tipo de indicador", vbInformation
        End If
        
    Else
        'Call SoloNumeros(Me.txtCodEPS, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub txtCodIndicador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
         Call Me.BUSCA_INDICADOR(IIf(Trim(txtCodIndicador.Text) = "", "''", Trim(txtCodIndicador.Text)), 2)
    Else
         'Call SoloNumeros(Me.txtCodIndicador, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub txtDesEps_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtTipRegistro.Text) <> "" Then
            If Paccion = "I" Then
                Call Me.BUSCA_EPS(2)
            End If
        Else
            MsgBox "Debe ingresar el tipo de registro", vbInformation
        End If
    End If
End Sub

Private Sub txtDesIndicador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Paccion = "I" Then
         Call Me.BUSCA_INDICADOR(IIf(Trim(txtCodIndicador.Text) = "", "''", Trim(txtCodIndicador.Text)), 2)
        End If
    End If
End Sub

Private Sub txtDesRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Paccion = "I" Then
            Call Me.BUSCA_REGISTRO(2)
        End If
    End If
End Sub

Private Sub txtTipRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtTipRegistro.Text) = "" Then
            Call Me.BUSCA_REGISTRO(2)
        Else
            antes1 = CInt(Trim(txtTipRegistro.Text))
            Call Me.BUSCA_REGISTRO(1)
        End If
        
        'Call AFP_Visible
        
    Else
        'Call SoloNumeros(Me.txtTipRegistro, KeyAscii, False, 0, 2)
    End If
End Sub

Public Sub AFP_Visible()
        If Trim(txtTipRegistro.Text) = 4 Then
            Label6.Visible = True
            txtAFP_Cod.Visible = True
            txtAFP_Des.Visible = True
            
            If Me.Height = 2670 Then
                Label3.Top = Label3.Top + 400
                txtCodEPS.Top = txtCodEPS.Top + 400
                txtDesEPS.Top = txtDesEPS.Top + 400
                
                Label4.Top = Label4.Top + 400
                Label5.Top = Label5.Top + 400
                DTPicker1.Top = DTPicker1.Top + 400
                DTPicker2.Top = DTPicker2.Top + 400
                
                FunctButt3.Top = FunctButt3.Top + 400
                
                Me.Height = 3200
            End If
        Else
            Label6.Visible = False
            txtAFP_Cod.Visible = False
            txtAFP_Des.Visible = False
            
            If Me.Height = 3200 Then
                Label3.Top = Label3.Top - 400
                txtCodEPS.Top = txtCodEPS.Top - 400
                txtDesEPS.Top = txtDesEPS.Top - 400
                
                Label4.Top = Label4.Top - 400
                Label5.Top = Label5.Top - 400
                DTPicker1.Top = DTPicker1.Top - 400
                DTPicker2.Top = DTPicker2.Top - 400
                
                FunctButt3.Top = FunctButt3.Top - 400
                
                Me.Height = 2670
            End If
        End If
End Sub


Public Sub BUSCA_INDICADOR(Indicador As String, col As Integer)
On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Dim sel1, sel2, from, where, order As String
    Dim Tipo As String
    
    
    order = " order by 1 asc"
    Tipo = Trim(txtTipRegistro.Text)
    
'    If Trim(txtTipRegistro.Text) <> "" Then
'         antes2 = CInt(Trim(txtTipRegistro.Text))
'    End If
    
    If Tipo = "" Then
        MsgBox "Debe ingresar el Tipo de Registro", vbInformation
    Else
        If Tipo = 2 Then
                sel1 = "SELECT Cod_Tipo_Trabajador as 'Código',Des_Tipo_Trabajador AS 'Descripción' "
                from = "FROM rh_tipoTrabajadores "
                cad = sel1 & from
                where = " where Cod_Tipo_Trabajador = '" & Indicador & "' "
        ElseIf Tipo = 3 Then
                sel1 = "SELECT cod_reg_aseg_salud as 'Código',Des_reg_aseg_salud AS 'Descripción' "
                from = "FROM RH_REGIMEN_ASEGUR_SALUD "
                cad = sel1 & from
                where = " where cod_reg_aseg_salud = '" & Indicador & "' "
        ElseIf Tipo = 4 Then
                sel1 = "SELECT Cod_Regimen_Pensionario as 'Código',Des_Regimen_Pensionario AS 'Descripción' "
                from = "FROM dbo.RH_Regimen_Pensionario "
                cad = sel1 & from
                where = " where Cod_Regimen_Pensionario = '" & Indicador & "' "
        ElseIf Tipo = 5 Then
                sel1 = "SELECT Cod_SCTR_Salud as 'Código',Des_SCTR_Salud AS 'Descripción' "
                from = "FROM dbo.RH_Tipo_SCTR_Salud "
                cad = sel1 & from
                where = " where Cod_SCTR_Salud = '" & Indicador & "' "
        End If
    
        If (Tipo = 2 Or Tipo = 3 Or Tipo = 4 Or Tipo = 5) And Indicador = "" Then
            Set oTipo.oparent = Me
            oTipo.sQuery = cad & order
            oTipo.Cargar_Datos
            oTipo.Show 1
            If CODIGO <> "" Then
                Me.txtCodIndicador = Trim(CODIGO)
            End If
            If DESCRIPCION <> "" Then
                Me.txtDesIndicador = Trim(DESCRIPCION)
            End If
            Set oTipo = Nothing
            Set Rs = Nothing
        Else
            If Tipo = 2 Then
                sel2 = "SELECT Des_Tipo_Trabajador AS 'Descripción' "
            ElseIf Tipo = 3 Then
                sel2 = "SELECT Des_reg_aseg_salud AS 'Descripción' "
            ElseIf Tipo = 4 Then
                sel2 = "SELECT Des_Regimen_Pensionario AS 'Descripción' "
            ElseIf Tipo = 5 Then
                sel2 = "SELECT Des_SCTR_Salud AS 'Descripción' "
            End If
            strSQL = sel2 & from & where
            Me.txtDesIndicador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
            If Me.txtDesIndicador.Text = "" Then
                Set oTipo.oparent = Me
                oTipo.sQuery = cad & order
                oTipo.Cargar_Datos
                oTipo.Show 1
                If CODIGO <> "" Then
                   Me.txtCodIndicador = Trim(CODIGO)
                End If
                If DESCRIPCION <> "" Then
                   Me.txtDesIndicador = Trim(DESCRIPCION)
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
            End If
    End If

If Me.txtTipRegistro.Text <> "" Then
    If CInt(Me.txtTipRegistro.Text) = 3 Then
       txtCodEPS.Enabled = True
       txtDesEPS.Enabled = True
       txtCodEPS.SetFocus
    Else
       txtCodEPS.Enabled = False
       txtDesEPS.Enabled = False
       If txtAFP_Cod.Enabled = True Then
            txtAFP_Cod.SetFocus
       Else
            FunctButt3.SetFocus
       End If
    End If
Else
     If Paccion = "I" Then
        Me.txtCodIndicador.SetFocus
     Else
        Me.txtDesIndicador.SetFocus
     End If
    
End If
    
    'If Trim(txtTipRegistro.Text) <> "" Then
        'If antes1 <> CInt(Trim(txtTipRegistro.Text)) Then
            txtCodEPS.Text = ""
            txtDesEPS.Text = ""
        'End If
    'End If
    
    CODIGO = ""
    DESCRIPCION = ""
  End If
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA INDICADOR"
End Sub

Public Sub BUSCA_AFP(afp As Integer)
On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Select Case afp
        Case 1:
                    strSQL = "SELECT Descripcion AS 'Descripción' FROM RH_afp_personal where Cod_regimen_pensionario ='" & Trim(txtCodIndicador.Text) & "'"
                    Me.txtAFP_Des.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    If Me.txtAFP_Des.Text = "" Then
                       Set oTipo.oparent = Me
                    
                        oTipo.sQuery = "SELECT Cod_afp AS 'Código',Descripcion AS 'Descripción' FROM RH_afp_personal ORDER BY 1 asc"
                        oTipo.Cargar_Datos
                        oTipo.Show 1
                        If CODIGO <> "" Then
                            Me.txtAFP_Cod = Trim(CODIGO)
                        End If
                        If DESCRIPCION <> "" Then
                            Me.txtAFP_Des = Trim(DESCRIPCION)
                        End If
                        
                        Set oTipo = Nothing
                        Set Rs = Nothing
                    End If
                    
        Case 2:
                    Set oTipo.oparent = Me
                    
                    oTipo.sQuery = "SELECT Cod_afp AS 'Código',Descripcion AS 'Descripción' FROM RH_afp_personal where Cod_regimen_pensionario ='" & Trim(txtCodIndicador.Text) & "' ORDER BY 1 asc"
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If CODIGO <> "" Then
                        Me.txtAFP_Cod = Trim(CODIGO)
                    End If
                    If DESCRIPCION <> "" Then
                        Me.txtAFP_Des = Trim(DESCRIPCION)
                    End If
                    
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    
    End Select
    CODIGO = ""
    DESCRIPCION = ""
    FunctButt3.SetFocus
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO REGISTRO"
End Sub


Public Sub BUSCA_EPS(EPS As Integer)
On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Select Case EPS
        Case 1:
                    strSQL = "SELECT Des_EPS AS 'Descripción' FROM RH_EPS where Cod_EPS ='" & Trim(txtCodEPS.Text) & "'"
                    Me.txtDesEPS.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    If Me.txtDesEPS.Text = "" Then
                       Set oTipo.oparent = Me
                    
                        oTipo.sQuery = "SELECT Cod_EPS AS 'Código',Des_EPS AS 'Descripción' FROM RH_EPS ORDER BY 1 asc"
                        oTipo.Cargar_Datos
                        oTipo.Show 1
                        If CODIGO <> "" Then
                            Me.txtCodEPS = Trim(CODIGO)
                        End If
                        If DESCRIPCION <> "" Then
                            Me.txtDesEPS = Trim(DESCRIPCION)
                        End If
                        
                        Set oTipo = Nothing
                        Set Rs = Nothing
                    End If
                    
        Case 2:
                    Set oTipo.oparent = Me
                    
                    oTipo.sQuery = "SELECT Cod_EPS AS 'Código',Des_EPS AS 'Descripción' FROM RH_EPS ORDER BY 1 asc"
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If CODIGO <> "" Then
                        Me.txtCodEPS = Trim(CODIGO)
                    End If
                    If DESCRIPCION <> "" Then
                        Me.txtDesEPS = Trim(DESCRIPCION)
                    End If
                    
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    
    End Select
    CODIGO = ""
    DESCRIPCION = ""
    FunctButt3.SetFocus
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO REGISTRO"
End Sub
