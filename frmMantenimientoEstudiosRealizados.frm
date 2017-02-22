VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmMantenimientoEstudiosRealizados 
   BackColor       =   &H8000000A&
   Caption         =   "Adicionar Estudio"
   ClientHeight    =   3915
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6675
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   6675
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   7
      Top             =   1200
      Width           =   6375
      Begin MSComCtl2.DTPicker DtpAÒo_Egreso 
         Height          =   300
         Left            =   1560
         TabIndex        =   18
         Top             =   1320
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   90570755
         CurrentDate     =   43075
      End
      Begin VB.TextBox TxtDes_Carrera 
         Height          =   285
         Left            =   2640
         TabIndex        =   17
         Top             =   960
         Width           =   3495
      End
      Begin VB.TextBox TxtCod_Carrera 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1560
         MaxLength       =   6
         TabIndex        =   16
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox TxtDes_Institucion 
         Height          =   285
         Left            =   2640
         TabIndex        =   15
         Top             =   600
         Width           =   3495
      End
      Begin VB.TextBox TxtCod_Institucion 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1560
         MaxLength       =   9
         TabIndex        =   14
         Top             =   600
         Width           =   1095
      End
      Begin VB.CheckBox ChkIndicadorIE 
         Caption         =   "EducaciÛn Completa en I.E Per˙"
         Height          =   375
         Left            =   3360
         TabIndex        =   13
         Top             =   1320
         Value           =   1  'Checked
         Width           =   2775
      End
      Begin VB.TextBox txtCodNivelEstudio 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1560
         MaxLength       =   2
         TabIndex        =   3
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox txtDesNivelEstudio 
         Height          =   285
         Left            =   2060
         TabIndex        =   4
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Nivel Estudio :"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   1020
      End
      Begin VB.Label Label7 
         Caption         =   "Carrera :"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label6 
         Caption         =   "AÒo Egreso :"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   1320
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "InstituciÛn :"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   600
         Width           =   1455
      End
   End
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6375
      Begin VB.TextBox Txt_Codigo_Trabajador 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox Txt_Trabajador 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Top             =   600
         Width           =   4950
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   765
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2040
      TabIndex        =   8
      Top             =   3240
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMantenimientoEstudiosRealizados.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMantenimientoEstudiosRealizados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL  As String

Public sopcion As String
Public scod_fabrica As String
Public stip_Trabajador As String
Public Codigo As String
Public Descripcion As String

Public Sec As Integer

Private Sub Form_Load()

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        SALVAR_DATOS
    Case "CANCELAR"
        Unload Me
End Select

End Sub


Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
    
    If Len(txtCodNivelEstudio.Text) = 0 Then MsgBox "Indique el Nivel de Estudio..", vbExclamation, "Aviso": Exit Sub
    If Len(TxtCod_Institucion.Text) = 0 Then MsgBox "Indique la InstituciÛn..", vbExclamation, "Aviso": Exit Sub
    If Len(TxtCod_Carrera.Text) = 0 Then MsgBox "Indique la Carrera..", vbExclamation, "Aviso": Exit Sub
    
    Screen.MousePointer = vbHourglass

    strSQL = "EXEC Rh_Actualiza_Estudios_Realizados '" & _
    sopcion & "','" & _
    scod_fabrica & "','" & _
    stip_Trabajador & "','" & _
    Me.Txt_Codigo_Trabajador & "'," & _
    Sec & ",'" & _
    Me.txtCodNivelEstudio & "','" & _
    IIf(Me.ChkIndicadorIE.Value = 1, "S", "N") & "','" & _
    Me.TxtCod_Institucion & "','" & _
    Me.TxtCod_Carrera & "','" & _
    Format(DtpAÒo_Egreso.Value, "YYYY") & "','" & _
    vusu & "'"

    ExecuteCommandSQL cCONNECT, strSQL

    Screen.MousePointer = vbDefault
    MsgBox "Los datos fueron procesados con Èxito.", vbInformation, "Mensaje"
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If Codigo <> "" Then
            txtCodNivelEstudio = RTrim(Codigo)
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If Codigo <> "" Then
            TxtCod_Institucion = RTrim(Codigo)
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If Codigo <> "" Then
            TxtCod_Carrera = RTrim(Codigo)
            TxtDes_Carrera = RTrim(Descripcion)

        End If
        
        Me.DtpAÒo_Egreso.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing

End Sub

