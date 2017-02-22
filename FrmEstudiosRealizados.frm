VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmEstudiosRealizados 
   Caption         =   "Estudios Realizados"
   ClientHeight    =   2610
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6600
   LinkTopic       =   "Form1"
   ScaleHeight     =   2610
   ScaleWidth      =   6600
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraEstRea 
      Caption         =   "Estudios Realizados"
      Height          =   2415
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6375
      Begin VB.TextBox txtDesNivelEstudio 
         Height          =   285
         Left            =   2060
         TabIndex        =   3
         Top             =   315
         Width           =   2055
      End
      Begin VB.TextBox txtCodNivelEstudio 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1560
         MaxLength       =   2
         TabIndex        =   2
         Top             =   315
         Width           =   495
      End
      Begin VB.CheckBox ChkIndicadorIE 
         Caption         =   "Estudios Culminados"
         Height          =   195
         Left            =   3360
         TabIndex        =   12
         Top             =   1440
         Value           =   1  'Checked
         Width           =   2775
      End
      Begin VB.TextBox TxtCod_Institucion 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1560
         MaxLength       =   9
         TabIndex        =   5
         Top             =   675
         Width           =   1095
      End
      Begin VB.TextBox TxtDes_Institucion 
         Height          =   285
         Left            =   2640
         TabIndex        =   6
         Top             =   675
         Width           =   3495
      End
      Begin VB.TextBox TxtCod_Carrera 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1560
         MaxLength       =   6
         TabIndex        =   8
         Top             =   1035
         Width           =   1095
      End
      Begin VB.TextBox TxtDes_Carrera 
         Height          =   285
         Left            =   2640
         TabIndex        =   9
         Top             =   1035
         Width           =   3495
      End
      Begin MSComCtl2.DTPicker DtpAÒo_Egreso 
         Height          =   300
         Left            =   1560
         TabIndex        =   11
         Top             =   1387
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   107479043
         CurrentDate     =   43075
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   2040
         TabIndex        =   13
         Top             =   1800
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmEstudiosRealizados.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label69 
         AutoSize        =   -1  'True
         Caption         =   "InstituciÛn :"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   720
         Width           =   810
      End
      Begin VB.Label Label68 
         AutoSize        =   -1  'True
         Caption         =   "AÒo Egreso :"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   1440
         Width           =   915
      End
      Begin VB.Label Label67 
         AutoSize        =   -1  'True
         Caption         =   "Carrera :"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1080
         Width           =   600
      End
      Begin VB.Label Label64 
         AutoSize        =   -1  'True
         Caption         =   "Nivel Estudio :"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   1020
      End
   End
End
Attribute VB_Name = "FrmEstudiosRealizados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL  As String
Public oParent As Object
Public sopcion As String
Public scod_fabrica As String
Public stip_trabajador As String
Public codigo As String
Public Descripcion As String

Public Sec As Integer

Public sNivelEstudio As String
Public sInstiEdu As String
Public sCarrera As String
Public sAnnoEgreso As String
Public sIndicadorIE As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        SALVAR_DATOS
    Case "CANCELAR"
        Unload Me
End Select

End Sub


Sub SALVAR_DATOS()
'    Dim Con As New ADODB.Connection
'    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
    
    If Len(txtCodNivelEstudio.Text) = 0 Then MsgBox "Indique el Nivel de Estudio..", vbExclamation, "Aviso": Exit Sub
    If Len(TxtCod_Institucion.Text) = 0 Then MsgBox "Indique la InstituciÛn..", vbExclamation, "Aviso": Exit Sub
    If Len(TxtCod_Carrera.Text) = 0 Then MsgBox "Indique la Carrera..", vbExclamation, "Aviso": Exit Sub
    
'    Screen.MousePointer = vbHourglass
'
'    strSQL = "EXEC Rh_Actualiza_Estudios_Realizados '" & _
'    sopcion & "','" & _
'    scod_fabrica & "','" & _
'    stip_trabajador & "','" & _
'    Me.Txt_Codigo_Trabajador & "'," & _
'    Sec & ",'" & _
'    Me.txtCodNivelEstudio & "','" & _
'    IIf(Me.ChkIndicadorIE.Value = 1, "S", "N") & "','" & _
'    Me.TxtCod_Institucion & "','" & _
'    Me.TxtCod_Carrera & "','" & _
'    Format(DtpAÒo_Egreso.Value, "YYYY") & "','" & _
'    vusu & "'"
'
'    ExecuteCommandSQL cCONNECT, strSQL

'    Screen.MousePointer = vbDefault
'    MsgBox "Los datos fueron procesados con Èxito.", vbInformation, "Mensaje"

    sNivelEstudio = txtCodNivelEstudio.Text
    sInstiEdu = TxtCod_Institucion.Text
    sCarrera = TxtCod_Carrera.Text
    sAnnoEgreso = Format(DtpAÒo_Egreso.Value, "YYYY")
    sIndicadorIE = IIf(Me.ChkIndicadorIE.Value = 1, "S", "N")

    Unload Me
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub

Private Sub TxtCod_Carrera_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.TxtCod_Carrera.Text) = "" Then
            Call Me.BuscaCarrera(3)
        Else
            Call Me.BuscaCarrera(1)
        End If
    End If
End Sub

Private Sub TxtCod_Institucion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.TxtCod_Institucion.Text) = "" Then
            Call Me.BuscaInstitucion(3)
        Else
            Call Me.BuscaInstitucion(1)
        End If
    End If
End Sub

Private Sub txtCodNivelEstudio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodNivelEstudio.Text) = "" Then
            Call Me.BuscaNivel(3)
        Else
            Call Me.BuscaNivel(1)
        End If
    End If
End Sub

Private Sub TxtDes_Carrera_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(TxtDes_Carrera.Text) = "" Then
        Call Me.BuscaCarrera(3)
      Else
         Call Me.BuscaCarrera(2)
      End If
    End If
End Sub

Private Sub TxtDes_Institucion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(TxtDes_Institucion.Text) = "" Then
        Call Me.BuscaInstitucion(3)
      Else
         Call Me.BuscaInstitucion(2)
      End If
    End If
End Sub

Private Sub txtDesNivelEstudio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDesNivelEstudio.Text) = "" Then
        Call Me.BuscaNivel(3)
      Else
         Call Me.BuscaNivel(2)
      End If
    End If
End Sub

Public Sub BuscaNivel(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset

    
    strSQL = " SELECT RTRIM(Cod_Nivel) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM RH_Niveles_Estudio WHERE "
    Me.txtCodNivelEstudio = Trim(txtCodNivelEstudio)
    Me.txtDesNivelEstudio = Trim(txtDesNivelEstudio)
    'sField = txtCod_Modulo
    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_Nivel   like '%" & Trim(txtCodNivelEstudio.Text) & "%'  "
    Case 2: strSQL = strSQL & " Descripcion  like '%" & Trim(txtDesNivelEstudio.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Nivel) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM RH_Niveles_Estudio  "
    End Select
    
    
    txtCodNivelEstudio = ""
    txtDesNivelEstudio = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If codigo <> "" Then
            txtCodNivelEstudio = RTrim(codigo)
            txtDesNivelEstudio = RTrim(Descripcion)
        End If
        TxtCod_Institucion.Text = ""
        TxtDes_Institucion.Text = ""
        
        TxtCod_Carrera.Text = ""
        TxtDes_Carrera.Text = ""
        
        Me.TxtCod_Institucion.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing

End Sub

Public Sub BuscaInstitucion(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset

    strSQL = " SELECT RTRIM(Cod_InsEdu) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM TR_Institucion_Educativa WHERE Cod_Nivel_Educativo='" & txtCodNivelEstudio.Text & "' AND "
    Me.TxtCod_Institucion = Trim(TxtCod_Institucion)
    Me.TxtDes_Institucion = Trim(TxtDes_Institucion)
    'sField = txtCod_Modulo
    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_InsEdu   like '%" & Trim(TxtCod_Institucion.Text) & "%'  "
    Case 2: strSQL = strSQL & " Descripcion  like '%" & Trim(TxtDes_Institucion.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_InsEdu) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM TR_Institucion_Educativa WHERE Cod_Nivel_Educativo='" & txtCodNivelEstudio.Text & "' "
    End Select
        
    TxtCod_Institucion = ""
    TxtDes_Institucion = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If codigo <> "" Then
            TxtCod_Institucion = RTrim(codigo)
            TxtDes_Institucion = RTrim(Descripcion)

        End If
        TxtCod_Carrera.Text = ""
        TxtDes_Carrera.Text = ""
        Me.TxtCod_Carrera.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing

End Sub

Public Sub BuscaCarrera(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset

    strSQL = " SELECT RTRIM(Cod_Carrera) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM TR_Institucion_Educativa_Carrera WHERE Cod_InsEdu='" & TxtCod_Institucion.Text & "' AND "
    Me.TxtCod_Carrera = Trim(TxtCod_Carrera)
    Me.TxtDes_Carrera = Trim(TxtDes_Carrera)
    'sField = txtCod_Modulo
    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_Carrera  like '%" & Trim(TxtCod_Carrera.Text) & "%'  "
    Case 2: strSQL = strSQL & " Descripcion  like '%" & Trim(TxtDes_Carrera.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Carrera) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM TR_Institucion_Educativa_Carrera WHERE Cod_InsEdu='" & TxtCod_Institucion.Text & "' "
    End Select
       
    TxtCod_Carrera = ""
    TxtDes_Carrera = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If codigo <> "" Then
            TxtCod_Carrera = RTrim(codigo)
            TxtDes_Carrera = RTrim(Descripcion)

        End If
        
        Me.DtpAÒo_Egreso.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing

End Sub



