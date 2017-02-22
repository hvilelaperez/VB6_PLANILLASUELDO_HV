VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form frmRH_ManSobreTiempoCenCos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Autorizacion de SobreTiempos en Centro de Costos"
   ClientHeight    =   6525
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8640
   LinkTopic       =   "Form1"
   ScaleHeight     =   6525
   ScaleWidth      =   8640
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GEX 
      Height          =   4305
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   8630
      _ExtentX        =   15214
      _ExtentY        =   7594
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmRH_ManSobreTiempoCenCos.frx":0000
      Column(2)       =   "frmRH_ManSobreTiempoCenCos.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmRH_ManSobreTiempoCenCos.frx":016C
      FormatStyle(2)  =   "frmRH_ManSobreTiempoCenCos.frx":02A4
      FormatStyle(3)  =   "frmRH_ManSobreTiempoCenCos.frx":0354
      FormatStyle(4)  =   "frmRH_ManSobreTiempoCenCos.frx":0408
      FormatStyle(5)  =   "frmRH_ManSobreTiempoCenCos.frx":04E0
      FormatStyle(6)  =   "frmRH_ManSobreTiempoCenCos.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmRH_ManSobreTiempoCenCos.frx":0678
   End
   Begin VB.Frame fanGrupo 
      Height          =   1455
      Left            =   50
      TabIndex        =   6
      Top             =   4320
      Width           =   8570
      Begin VB.TextBox txtNomCC 
         Height          =   285
         Left            =   3480
         TabIndex        =   5
         Top             =   960
         Width           =   4905
      End
      Begin VB.TextBox txtCodCC 
         Height          =   285
         Left            =   1800
         MaxLength       =   3
         TabIndex        =   4
         Top             =   960
         Width           =   1695
      End
      Begin VB.TextBox txtNomUsuario 
         Height          =   285
         Left            =   3480
         TabIndex        =   1
         Top             =   240
         Width           =   4905
      End
      Begin VB.TextBox txtCodUsuario 
         Height          =   285
         Left            =   1800
         MaxLength       =   15
         TabIndex        =   0
         Top             =   240
         Width           =   1695
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   3480
         TabIndex        =   3
         Top             =   600
         Width           =   4905
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1800
         MaxLength       =   3
         TabIndex        =   2
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Usuario"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   360
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fábrica"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Centro de Costos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   1080
         Width           =   1500
      End
   End
   Begin Mantenimientos.MantFunc MantFunct1 
      Height          =   540
      Left            =   2535
      TabIndex        =   11
      Top             =   5880
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmRH_ManSobreTiempoCenCos.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   5880
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRH_ManSobreTiempoCenCos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String
Private sAccion As String * 1
Public Codigo As String, Descripcion As String



Private Sub Form_Load()
    Call Llenar_Grilla: Call Habilitar_Datos(False): HabilitaMant Me.MantFunct1, "ADICIONAR/ELIMINAR"
End Sub

Private Sub GEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Cargar_Datos
End Sub

Private Sub MantFunct1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Dim ELIMINAR As Integer
    Dim vRow As Long
    Select Case ActionName
        Case "ADICIONAR"
            sAccion = "I"
            Call Habilitar_Datos(True)
            Call Limpiar_Datos
            HabilitaMant Me.MantFunct1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sAccion = "U"
            Call Habilitar_Datos(True)
            HabilitaMant Me.MantFunct1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            If MsgBox("Desea eliminar el registro seleccionado?", vbQuestion + vbYesNo, "Departamento de Sistemas") = vbNo Then Exit Sub
            sAccion = "D"
            Call EjecutarTransaccion(sAccion)
        Case "GRABAR"
            If EjecutarTransaccion(sAccion) Then
                Call Habilitar_Datos(False)
                HabilitaMant Me.MantFunct1, "ADICIONAR/ELIMINAR"
            End If
        Case "DESHACER"
            Call Limpiar_Datos
            Call Cargar_Datos
            Call Habilitar_Datos(False)
            HabilitaMant Me.MantFunct1, "ADICIONAR/ELIMINAR"
            sAccion = Empty
         Case "SALIR"
            Unload Me
      End Select
End Sub

Private Sub txtCodUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaUsuario 1
    End If
End Sub

Private Sub txtNomUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaUsuario 2
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaFabrica 1
    End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaFabrica 2
    End If
End Sub

Private Sub txtCodCC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaCC 1
    End If
End Sub

Private Sub txtNomCC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0: BuscaCC 2
    End If
End Sub



'*****************************************************************************************************************************
'==> Procedimientos de Usuarios
'*****************************************************************************************************************************
Private Function EjecutarTransaccion(ByVal sOpcion As String) As Boolean
    On Error GoTo ERROR
    Dim oCn As New Connection
    Dim oCmd As New Command
    
    oCn.Open cCONNECT
    With oCmd
        .ActiveConnection = oCn
        .CommandType = adCmdStoredProc
        .CommandText = "RH_MAN_SOBRETIEMPO_CENTRO_COSTOS"
        .Parameters.Append .CreateParameter("@OPC_MAN", adChar, adParamInput, 1, sOpcion)
        .Parameters.Append .CreateParameter("@COD_USU", adChar, adParamInput, 15, Trim(Me.txtCodUsuario.Text))
        .Parameters.Append .CreateParameter("@COD_FAB", adChar, adParamInput, 3, Trim(Me.Txtcod_Fabrica.Text))
        .Parameters.Append .CreateParameter("@COD_CC", adChar, adParamInput, 16, Trim(Me.txtCodCC.Text))
        .Execute
    End With
    Set oCmd = Nothing
    Call Llenar_Grilla: Call Cargar_Datos
    Select Case sAccion
        Case "I"
            MsgBox "Se ha ingresado un nuevo registro de" & vbNewLine & "manera satisfactoria...", vbInformation, "Departamento de Sistemas"
        Case "U"
            MsgBox "Se ha modificado los datos del registro" & vbNewLine & "seleccionado de manera satisfactoria...", vbInformation, "Departamento de Sistemas"
        Case "D"
            MsgBox "Se ha eliminado el registro seleccionado" & vbNewLine & "de manera satisfactoria...", vbInformation, "Departamento de Sistemas"
    End Select
    sAccion = Empty: EjecutarTransaccion = True
    
    Exit Function
ERROR:
    EjecutarTransaccion = False: Set oCmd = Nothing
    ErrorHandler Err, "Autorizacion de SobreTiempos [" & IIf(sAccion = "I", "Agregar registro] ", IIf(sAccion = "U", "Modificar registro] ", "Elminar registro] "))
End Function


Private Sub HabilitaMant(CTL As Object, BOTONES As String)
    CTL.FunctionsUser = BOTONES
End Sub

Private Sub Limpiar_Datos()
    Me.txtCodUsuario.Text = Empty
    Me.txtNomUsuario.Text = Empty
    Me.Txtcod_Fabrica.Text = Empty
    Me.TxtNom_Fabrica.Text = Empty
    Me.txtCodCC.Text = Empty
    Me.txtNomCC.Text = Empty
    Me.txtNomUsuario.SetFocus
End Sub

Private Sub Habilitar_Datos(ByVal blSW As Boolean)
    Me.txtCodUsuario.Enabled = blSW
    Me.txtNomUsuario.Enabled = blSW
    Me.Txtcod_Fabrica.Enabled = blSW
    Me.TxtNom_Fabrica.Enabled = blSW
    Me.txtCodCC.Enabled = blSW
    Me.txtNomCC.Enabled = blSW
End Sub

Private Sub Llenar_Grilla()
    strSQL = "EXECUTE RH_ListaUsuarioCentroCosto_SobreTiempo"
    Set GEX.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GEX.Columns("Cod. Centro de Costo").Width = 0
    GEX.Columns("Cod. Fábrica").Width = 0
    GEX.Columns("Cod. Usuario").Width = 1500
    GEX.Columns("Usuario").Width = 2300
    GEX.Columns("Fábrica").Width = 2200
    GEX.Columns("Centro de Costo").Width = 2300
    Call Cargar_Datos
End Sub


Private Sub Cargar_Datos()
    If Me.GEX.RowCount > 0 Then
        Me.txtCodUsuario.Text = GEX.Value(GEX.Columns("Cod. Usuario").Index)
        Me.txtNomUsuario.Text = GEX.Value(GEX.Columns("Usuario").Index)
        Me.Txtcod_Fabrica.Text = GEX.Value(GEX.Columns("Cod. Fábrica").Index)
        Me.TxtNom_Fabrica.Text = GEX.Value(GEX.Columns("Fábrica").Index)
        Me.txtCodCC.Text = GEX.Value(GEX.Columns("Cod. Centro de Costo").Index)
        Me.txtNomCC.Text = GEX.Value(GEX.Columns("Centro de Costo").Index)
    End If
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
    Dim iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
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
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            txtNomCC.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub BuscaUsuario(Opcion As Integer)
    Dim iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT COD_USUARIO, NOM_USUARIO FROM SEGURIDAD..SEG_USUARIOS WHERE "
    txtCodUsuario = Trim(txtCodUsuario)
    txtNomUsuario = Trim(txtNomUsuario)
    Select Case Opcion
    Case 1: strSQL = strSQL & "COD_USUARIO like '%" & txtCodUsuario & "%'"
    Case 2: strSQL = strSQL & "NOM_USUARIO like '%" & txtNomUsuario & "%'"
    End Select
    
    txtCodUsuario = Empty
    txtNomUsuario = Empty
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodUsuario = rstAux!COD_USUARIO
            txtNomUsuario = rstAux!NOM_USUARIO
            TxtNom_Fabrica.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub BuscaCC(Opcion As Integer)
    Dim iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT COD_CENCOST, DESCRIPCION FROM RH_CENTROS_COSTOS WHERE COD_FABRICA = '" & Trim(Me.Txtcod_Fabrica.Text) & "' AND "
    txtCodCC = Trim(txtCodCC)
    txtNomCC = Trim(txtNomCC)
    Select Case Opcion
    Case 1: strSQL = strSQL & "COD_CENCOST like '%" & txtCodCC & "%'"
    Case 2: strSQL = strSQL & "DESCRIPCION like '%" & txtNomCC & "%'"
    End Select
    
    txtCodCC = Empty
    txtNomCC = Empty
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodCC = rstAux!COD_CENCOST
            txtNomCC = rstAux!Descripcion
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

