VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frm_Mantenimiento_Ubigeo 
   Caption         =   "Busqueda de Ubigeo"
   ClientHeight    =   2130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6825
   LinkTopic       =   "Form1"
   ScaleHeight     =   2130
   ScaleWidth      =   6825
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Ubigeo"
      Height          =   1395
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   6375
      Begin VB.TextBox txtdescdist 
         Height          =   300
         Left            =   2655
         TabIndex        =   6
         Top             =   930
         Width           =   3030
      End
      Begin VB.TextBox txtcoddist 
         Height          =   300
         Left            =   1875
         TabIndex        =   5
         Top             =   930
         Width           =   780
      End
      Begin VB.TextBox txtdescdepar 
         Height          =   300
         Left            =   2655
         TabIndex        =   2
         Top             =   255
         Width           =   3060
      End
      Begin VB.TextBox txtcoddepar 
         Height          =   300
         Left            =   1860
         TabIndex        =   1
         Top             =   255
         Width           =   780
      End
      Begin VB.TextBox txtdescprov 
         Height          =   300
         Left            =   2640
         TabIndex        =   4
         Top             =   585
         Width           =   3075
      End
      Begin VB.TextBox txtcodprov 
         Height          =   300
         Left            =   1860
         TabIndex        =   3
         Top             =   585
         Width           =   765
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Distrito"
         Height          =   195
         Left            =   405
         TabIndex        =   10
         Top             =   990
         Width           =   480
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Departamento"
         Height          =   195
         Left            =   390
         TabIndex        =   9
         Top             =   300
         Width           =   1005
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Provincia"
         Height          =   195
         Left            =   375
         TabIndex        =   8
         Top             =   660
         Width           =   660
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2040
      TabIndex        =   7
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frm_Mantenimiento_Ubigeo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frm_Mantenimiento_Ubigeo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public saccion As String
Public scod_fabrica As String
Public stip_trabajador As String
Public scod_trabajador As String
Public sautoriza As String
Public cod_rtps As String
Public Codigo As String
Public Descripcion As String
Dim Strabaja As String
Dim SDepende As String
Dim spdt As String
Public Sec As Integer
Dim strSQL As String

'-------------------------------------------------------------------
Public CodDistrito As String
Public DesDistrito As String
'-------------------------------------------------------------------




Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
If txtcoddist.Text = "" Then
    MsgBox "Debe ingresar el Distrito"
Else
     If saccion = "M" Then
    Frm_MantenimientoFamiliar.scodubigeo = txtcoddist.Text
'    Frm_MantenimientoFamiliar
    Frm_MantenimientoFamiliar.sdesubigeo = txtdescdist.Text
    Else
    Frm_MantenimientoFamiliar.scoddomi = txtcoddist.Text
    Frm_MantenimientoFamiliar.sdesdomi = txtdescdist.Text
    End If
     Unload Me
Exit Sub
End If
Case "CANCELAR"
    Unload Me
End Select
End Sub

Public Sub BUSCA_DEPARTAMENTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT descripcion as 'Descripción' FROM  tg_ubigeo WHERE substring(cod_ubigeo,3,6)='0000' and cod_departamento = '" & Trim(Me.txtcoddepar.Text) & "'"
                    Me.txtdescdepar = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_departamento as 'Código', descripcion as 'Descripción' FROM tg_ubigeo WHERE substring(cod_ubigeo,3,6)='0000' and descripcion LIKE '%" & Trim(Me.txtdescdepar.Text) & "%' ORDER BY cod_departamento"
                    Else
                        oTipo.sQuery = "SELECT cod_departamento as 'Código', descripcion AS 'Descripción' FROM tg_ubigeo where substring(cod_ubigeo,3,6)='0000' ORDER BY cod_departamento"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcoddepar = Trim(Codigo)
                        Me.txtdescdepar = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA AFP"
End Sub

Public Sub BUSCA_PROVINCIA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT descripcion as 'Descripción' FROM  tg_ubigeo WHERE substring(cod_ubigeo,5,6)='00'  and substring(cod_ubigeo,3,6)<>'0000' and cod_departamento= '" & Trim(Me.txtcoddepar.Text) & "' and cod_provincia = '" & Trim(Me.txtcodprov.Text) & "'"
                    Me.txtdescprov = Trim(DevuelveCampo(strSQL, cCONNECT))
        
        Case 11:
                    strSQL = "SELECT descripcion as 'Descripción' FROM  tg_ubigeo WHERE  cod_departamento= '" & Trim(Me.txtcoddepar.Text) & "' and cod_ubigeo= '" & Trim(Me.txtcoddist.Text) & "' and cod_provincia = '" & Trim(Me.txtcodprov.Text) & "'"
                    Me.txtdescprov = Trim(DevuelveCampo(strSQL, cCONNECT))
        
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_provincia as 'Código', descripcion as 'Descripción' FROM tg_ubigeo WHERE substring(cod_ubigeo,5,6)='00'  and substring(cod_ubigeo,3,6)<>'0000' and cod_departamento='" & Trim(Me.txtcoddepar.Text) & "' and descripcion LIKE '%" & Trim(Me.txtdescprov.Text) & "%' ORDER BY cod_provincia"
                    Else
                        oTipo.sQuery = "SELECT cod_provincia as 'Código', descripcion AS 'Descripción' FROM tg_ubigeo where substring(cod_ubigeo,5,6)='00'  and substring(cod_ubigeo,3,6)<>'0000' and cod_departamento='" & Trim(Me.txtcoddepar.Text) & "' ORDER BY cod_provincia"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcodprov = Trim(Codigo)
                        Me.txtdescprov = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    
        Case 22:
                    Dim oTipo1 As New frmBusqGeneral
                    Dim RS1 As New ADODB.Recordset
                    Set oTipo1.oParent = Me
                    
                    If Tipo = 22 Then
                        oTipo1.sQuery = "SELECT cod_provincia as 'Código', descripcion as 'Descripción' FROM tg_ubigeo WHERE cod_departamento='" & Trim(Me.txtcoddepar.Text) & "' and cod_ubigeo='" & Trim(Me.txtcoddist.Text) & "' and descripcion LIKE '%" & Trim(Me.txtdescprov.Text) & "%' ORDER BY cod_provincia"
                    Else
                        oTipo1.sQuery = "SELECT cod_provincia as 'Código', descripcion AS 'Descripción' FROM tg_ubigeo where cod_ubigeo='" & Trim(Me.txtcoddist.Text) & "' and cod_departamento='" & Trim(Me.txtcoddepar.Text) & "' ORDER BY cod_provincia"
                    End If
                    
                    oTipo1.Cargar_Datos
                    oTipo1.Show 1
                    If Codigo <> "" Then
                        Me.txtcodprov = Trim(Codigo)
                        Me.txtdescprov = Trim(Descripcion)
                        
                    End If
                    Set oTipo1 = Nothing
                    Set RS1 = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA AFP"
End Sub

Public Sub BUSCA_DISTRITO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT descripcion as 'Descripción' FROM  tg_ubigeo WHERE substring(cod_ubigeo,5,6)<>'00'  and substring(cod_ubigeo,3,6)<>'0000' and cod_departamento= '" & Trim(Me.txtcoddepar.Text) & "' and cod_ubigeo = '" & Trim(Me.txtcoddist.Text) & "'"
                    Me.txtdescdist = Trim(DevuelveCampo(strSQL, cCONNECT))
        
        Case 11:
                    strSQL = "SELECT descripcion as 'Descripción' FROM  tg_ubigeo WHERE  cod_departamento= '" & Trim(Me.txtcoddepar.Text) & "' and cod_provincia= '" & Trim(Me.txtcodprov.Text) & "' and cod_ubigeo = '" & Trim(Me.txtcoddist.Text) & "'"
                    Me.txtdescdist = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_ubigeo as 'Código', descripcion as 'Descripción' FROM tg_ubigeo WHERE substring(cod_ubigeo,5,6)<>'00'  and substring(cod_ubigeo,3,6)<>'0000' and cod_departamento='" & Trim(Me.txtcoddepar.Text) & "' and descripcion LIKE '%" & Trim(Me.txtdescdist.Text) & "%' ORDER BY cod_ubigeo"
                    Else
                        oTipo.sQuery = "SELECT cod_ubigeo as 'Código', descripcion AS 'Descripción' FROM tg_ubigeo   substring(cod_ubigeo,5,6)<>'00'  and substring(cod_ubigeo,3,6)<>'0000' and cod_departamento='" & Trim(Me.txtcoddepar.Text) & "' ORDER BY cod_ubigeo"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcoddist = Trim(Codigo)
                        Me.txtdescdist = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
        Case 22:
                    Dim oTipo1 As New frmBusqGeneral
                    Dim RS1 As New ADODB.Recordset
                    Set oTipo1.oParent = Me
                    
                    If Tipo = 22 Then
                        oTipo1.sQuery = "SELECT cod_ubigeo as 'Código', descripcion as 'Descripción' FROM tg_ubigeo WHERE substring(cod_ubigeo,5,6)<>'00'  and substring(cod_ubigeo,3,6)<>'0000' and cod_departamento='" & Trim(Me.txtcoddepar.Text) & "' and cod_provincia='" & Trim(Me.txtcodprov.Text) & "' and descripcion LIKE '%" & Trim(Me.txtdescdist.Text) & "%' ORDER BY cod_ubigeo"
                    Else
                        oTipo1.sQuery = "SELECT cod_ubigeo as 'Código', descripcion AS 'Descripción' FROM tg_ubigeo where cod_provincia='" & Trim(Me.txtcodprov.Text) & "' and cod_departamento='" & Trim(Me.txtcoddepar.Text) & "' ORDER BY cod_ubigeo"
                    End If
                    
                    oTipo1.Cargar_Datos
                    oTipo1.Show 1
                    If Codigo <> "" Then
                        Me.txtcoddist = Trim(Codigo)
                        Me.txtdescdist = Trim(Descripcion)
                        
                    End If
                    Set oTipo1 = Nothing
                    Set RS1 = Nothing
    End Select
'-------------------------------------------------------------------
CodDistrito = Codigo
DesDistrito = Descripcion
'-------------------------------------------------------------------
        
    Codigo = ""
    Descripcion = ""

Exit Sub
hand:
ErrorHandler err, "BUSCA AFP"
End Sub
Private Sub txtcoddist_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If txtdescdepar.Text = "" And txtcoddepar.Text = "" Then
    MsgBox "Debe seleccionar un Departamento"
 Else
    If txtcoddist.Text <> "" Then
       If txtcodprov.Text = "" And txtdescprov.Text = "" Then
        BUSCA_DISTRITO (1)
       Else
       BUSCA_DISTRITO (11)
       End If
    Else
       If txtcodprov.Text = "" And txtdescprov.Text = "" Then
        BUSCA_DISTRITO (2)
       Else
       BUSCA_DISTRITO (22)
       End If
    End If
    FunctButt1.SetFocus

End If
End If
End Sub

Private Sub txtcodprov_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If txtdescdepar.Text = "" And txtcoddepar.Text = "" Then
    MsgBox "Debe seleccionar un Departamento"
 Else
    If txtcodprov.Text <> "" Then
       If txtcoddist.Text = "" And txtdescdist.Text = "" Then
        BUSCA_PROVINCIA (1)
       Else
       BUSCA_PROVINCIA (11)
       End If
    Else
       If txtcoddist.Text = "" And txtdescdist.Text = "" Then
        BUSCA_PROVINCIA (2)
       Else
       BUSCA_PROVINCIA (22)
       End If
    End If
   txtcoddist.SetFocus
End If
End If
End Sub


Private Sub txtcoddepar_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtcoddepar.Text <> "" Then
        BUSCA_DEPARTAMENTO (1)
        
    Else
        BUSCA_DEPARTAMENTO (2)
    End If
    txtcodprov.SetFocus
End If
End Sub


