VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form Frm_MantenimientoUbigeo 
   Caption         =   "Mantenimiento De Asignacion Familiar"
   ClientHeight    =   8925
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9945
   LinkTopic       =   "Form1"
   ScaleHeight     =   8925
   ScaleWidth      =   9945
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtresolucionElectoral 
      Height          =   300
      Left            =   2235
      TabIndex        =   37
      Top             =   4140
      Width           =   2580
   End
   Begin VB.Frame Frame1 
      Height          =   8310
      Left            =   15
      TabIndex        =   0
      Top             =   -60
      Width           =   9855
      Begin VB.TextBox txtnac2 
         Height          =   285
         Left            =   4590
         TabIndex        =   70
         Top             =   5295
         Width           =   615
      End
      Begin VB.TextBox txtdoc2 
         Height          =   285
         Left            =   7980
         TabIndex        =   69
         Top             =   2730
         Width           =   615
      End
      Begin VB.TextBox txttipo2 
         Height          =   300
         Left            =   4605
         TabIndex        =   68
         Top             =   1590
         Width           =   615
      End
      Begin VB.TextBox txtdesubidomicilio 
         Height          =   300
         Left            =   2970
         TabIndex        =   67
         Top             =   6690
         Width           =   3840
      End
      Begin VB.TextBox txtubiDomicilio 
         Height          =   300
         Left            =   1860
         TabIndex        =   66
         Top             =   6690
         Width           =   1080
      End
      Begin VB.TextBox txtdesubimunicipalidad 
         Height          =   300
         Left            =   4650
         TabIndex        =   65
         Top             =   4965
         Width           =   3840
      End
      Begin VB.TextBox txtrefe 
         Height          =   300
         Left            =   5115
         TabIndex        =   61
         Top             =   6330
         Width           =   4575
      End
      Begin VB.TextBox txtCodZona 
         Height          =   285
         Left            =   1890
         TabIndex        =   59
         Top             =   6315
         Width           =   615
      End
      Begin VB.TextBox txtDescZona 
         Height          =   285
         Left            =   2490
         TabIndex        =   58
         Top             =   6315
         Width           =   1575
      End
      Begin VB.TextBox TxtInt 
         Height          =   300
         Left            =   5865
         TabIndex        =   56
         Top             =   5940
         Width           =   1380
      End
      Begin VB.TextBox txtNumVia 
         Height          =   300
         Left            =   1890
         TabIndex        =   54
         Top             =   5970
         Width           =   1980
      End
      Begin VB.TextBox txtVia 
         Height          =   300
         Left            =   5880
         TabIndex        =   52
         Top             =   5580
         Width           =   3840
      End
      Begin VB.TextBox TxtCodTipVia 
         Height          =   300
         Left            =   1890
         TabIndex        =   50
         Top             =   5625
         Width           =   615
      End
      Begin VB.TextBox TxtDescTipVia 
         Height          =   300
         Left            =   2490
         TabIndex        =   49
         Top             =   5625
         Width           =   2055
      End
      Begin VB.TextBox txtcodnacionalidad 
         Height          =   300
         Left            =   1905
         TabIndex        =   47
         Top             =   5295
         Width           =   615
      End
      Begin VB.TextBox txtDescNacionalidad 
         Height          =   300
         Left            =   2505
         TabIndex        =   46
         Top             =   5295
         Width           =   2055
      End
      Begin VB.TextBox txtCodubiMunicipalidad 
         Height          =   300
         Left            =   3540
         TabIndex        =   44
         Top             =   4965
         Width           =   1080
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Si"
         Height          =   195
         Left            =   1995
         TabIndex        =   39
         Top             =   4665
         Width           =   600
      End
      Begin VB.OptionButton Option3 
         Caption         =   "No"
         Height          =   225
         Left            =   2820
         TabIndex        =   38
         Top             =   4665
         Width           =   585
      End
      Begin VB.CheckBox Check4 
         Caption         =   "Resolución Electoral"
         Height          =   255
         Left            =   225
         TabIndex        =   36
         Top             =   4260
         Width           =   1815
      End
      Begin VB.TextBox txtcodbaja 
         Height          =   300
         Left            =   4365
         TabIndex        =   33
         Top             =   1230
         Width           =   615
      End
      Begin VB.TextBox txtdescbaja 
         Height          =   300
         Left            =   4965
         TabIndex        =   32
         Top             =   1230
         Width           =   4185
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Inactivo"
         Height          =   240
         Left            =   1920
         TabIndex        =   30
         Top             =   1260
         Width           =   960
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Activo"
         Height          =   240
         Left            =   1035
         TabIndex        =   29
         Top             =   1260
         Width           =   855
      End
      Begin VB.TextBox txtcartamedica 
         Height          =   300
         Left            =   2220
         TabIndex        =   27
         Top             =   3825
         Width           =   2580
      End
      Begin VB.OptionButton optMasculino 
         Caption         =   "Masculino"
         Height          =   240
         Left            =   4215
         TabIndex        =   25
         Top             =   3150
         Value           =   -1  'True
         Width           =   1080
      End
      Begin VB.OptionButton optFemenino 
         Caption         =   "Femenino"
         Height          =   240
         Left            =   5625
         TabIndex        =   24
         Top             =   3165
         Width           =   1560
      End
      Begin VB.TextBox txtapell_mat 
         Height          =   300
         Left            =   5760
         TabIndex        =   21
         Top             =   2325
         Width           =   2370
      End
      Begin VB.TextBox txtapell_pat 
         Height          =   300
         Left            =   1905
         TabIndex        =   19
         Top             =   2310
         Width           =   2370
      End
      Begin VB.TextBox Txt_NumeroDoc 
         Height          =   285
         Left            =   5745
         TabIndex        =   17
         Top             =   2715
         Width           =   2175
      End
      Begin VB.TextBox TxtdescTipoDoc 
         Height          =   285
         Left            =   2490
         TabIndex        =   16
         Top             =   2715
         Width           =   3195
      End
      Begin VB.TextBox txtcodtipdoc 
         Height          =   285
         Left            =   1890
         TabIndex        =   15
         Top             =   2715
         Width           =   615
      End
      Begin VB.Frame Frame3 
         Height          =   855
         Left            =   945
         TabIndex        =   10
         Top             =   7365
         Width           =   8055
         Begin VB.CheckBox Check2 
            Caption         =   "Depende De Usted"
            Height          =   255
            Left            =   6000
            TabIndex        =   14
            Top             =   360
            Width           =   1815
         End
         Begin VB.CheckBox Check3 
            Caption         =   "Autorizado Por Gerencia"
            Height          =   255
            Left            =   3600
            TabIndex        =   13
            Top             =   360
            Width           =   2175
         End
         Begin VB.CheckBox Chk_Pdt 
            Caption         =   "Autorizado PDT"
            Height          =   255
            Left            =   1920
            TabIndex        =   12
            Top             =   360
            Width           =   2175
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Trabaja Empresa"
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   360
            Width           =   1815
         End
      End
      Begin VB.TextBox Txt_Grado 
         Height          =   300
         Left            =   1875
         TabIndex        =   4
         Top             =   7050
         Width           =   4890
      End
      Begin VB.TextBox Txt_Destipo 
         Height          =   300
         Left            =   2520
         TabIndex        =   2
         Top             =   1590
         Width           =   2055
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   300
         Left            =   1920
         TabIndex        =   1
         Top             =   1590
         Width           =   615
      End
      Begin VB.TextBox Txt_Nombre 
         Height          =   300
         Left            =   1920
         TabIndex        =   3
         Top             =   1950
         Width           =   4815
      End
      Begin NumBoxProject.NumBox inpFec_Nac 
         Height          =   285
         Left            =   1890
         TabIndex        =   41
         Top             =   3060
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   503
         TypeVal         =   3
         Mask            =   "99/99/9999"
         Formato         =   "dd/MM/yyyy"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   2
         Text            =   ""
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin NumBoxProject.NumBox inpFec_Ing 
         Height          =   285
         Left            =   1905
         TabIndex        =   42
         Top             =   3420
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   503
         TypeVal         =   3
         Mask            =   "99/99/9999"
         Formato         =   "dd/MM/yyyy"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   2
         Text            =   ""
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin NumBoxProject.NumBox inpFec_Baja 
         Height          =   285
         Left            =   4470
         TabIndex        =   43
         Top             =   3435
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   503
         TypeVal         =   3
         Mask            =   "99/99/9999"
         Formato         =   "dd/MM/yyyy"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   2
         Text            =   ""
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Ubigeo del Domicilio"
         Height          =   195
         Left            =   210
         TabIndex        =   64
         Top             =   6750
         Width           =   1515
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         Caption         =   "Referencia"
         Height          =   195
         Left            =   4170
         TabIndex        =   63
         Top             =   6390
         Width           =   780
      End
      Begin VB.Label Label23 
         Caption         =   "Tipo de Zona"
         Height          =   255
         Left            =   255
         TabIndex        =   60
         Top             =   6330
         Width           =   1335
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         Caption         =   "Núm. de Interior"
         Height          =   195
         Left            =   4230
         TabIndex        =   57
         Top             =   6000
         Width           =   1125
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         Caption         =   "Núm. de Vía"
         Height          =   195
         Left            =   255
         TabIndex        =   55
         Top             =   6015
         Width           =   900
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Nombre de Vía "
         Height          =   195
         Left            =   4755
         TabIndex        =   53
         Top             =   5610
         Width           =   1125
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Vía"
         Height          =   195
         Left            =   225
         TabIndex        =   51
         Top             =   5700
         Width           =   840
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Nacionalidad "
         Height          =   195
         Left            =   240
         TabIndex        =   48
         Top             =   5340
         Width           =   975
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Ubigeo de Distrito de la Partida de Nacimiento "
         Height          =   195
         Left            =   210
         TabIndex        =   45
         Top             =   5025
         Width           =   3300
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Vive con Trabajador"
         Height          =   195
         Left            =   330
         TabIndex        =   40
         Top             =   4695
         Width           =   1440
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Baja"
         Height          =   195
         Left            =   3570
         TabIndex        =   35
         Top             =   3495
         Width           =   810
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Motivo de Baja"
         Height          =   195
         Left            =   3165
         TabIndex        =   34
         Top             =   1275
         Width           =   1065
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Estado"
         Height          =   195
         Left            =   225
         TabIndex        =   31
         Top             =   1245
         Width           =   495
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   " Carta de Atención Médica"
         Height          =   195
         Left            =   180
         TabIndex        =   28
         Top             =   3885
         Width           =   1890
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Sexo"
         Height          =   195
         Left            =   3570
         TabIndex        =   26
         Top             =   3150
         Width           =   360
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Nacimiento"
         Height          =   195
         Left            =   225
         TabIndex        =   23
         Top             =   3150
         Width           =   1290
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Apelldo Materno"
         Height          =   195
         Left            =   4470
         TabIndex        =   22
         Top             =   2325
         Width           =   1155
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Apelldo Paterno"
         Height          =   195
         Left            =   225
         TabIndex        =   20
         Top             =   2310
         Width           =   1125
      End
      Begin VB.Label Label6 
         Caption         =   "Tipo Documento"
         Height          =   255
         Left            =   255
         TabIndex        =   18
         Top             =   2730
         Width           =   1335
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Ingreso "
         Height          =   195
         Left            =   255
         TabIndex        =   9
         Top             =   3495
         Width           =   1065
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Grado De Instruccion"
         Height          =   195
         Left            =   195
         TabIndex        =   8
         Top             =   7050
         Width           =   1515
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nombres"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1950
         Width           =   630
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   1590
         Width           =   315
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3735
      TabIndex        =   5
      Top             =   8340
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_MantenimientoUbigeo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      Caption         =   "Núm. de Interior"
      Height          =   195
      Left            =   0
      TabIndex        =   62
      Top             =   0
      Width           =   1125
   End
End
Attribute VB_Name = "Frm_MantenimientoUbigeo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Saccion As String
Public scod_fabrica As String
Public stip_Trabajador As String
Public scod_trabajador As String
Public sautoriza As String
Public cod_rtps As String
Public Codigo As String
Public DESCRIPCION As String
Dim Strabaja As String
Dim SDepende As String
Dim spdt As String
Public Sec As Integer
Dim strSQL As String


Private Sub Check1_Click()
If Check1.Value = Checked Then
    Strabaja = "SI"
Else
    Strabaja = "NO"
End If

End Sub

Private Sub Check2_Click()
If Check2.Value = Checked Then
    SDepende = "SI"
Else
    SDepende = "NO"
End If
End Sub

Private Sub Check3_Click()
If Check3.Value = Checked Then
    sautoriza = "S"
Else
    sautoriza = "N"
End If

End Sub

Private Sub Chk_Pdt_Click()
If Chk_Pdt.Value = Checked Then
    spdt = "S"
Else
    spdt = "N"
End If

End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
   DTPicker2.SetFocus
End If


End Sub

Public Sub BUSCA_PARENTESCO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción',cod_rtps as 'cod_rtps' FROM  Rh_Tipo_Parentesco WHERE flg_seleccionable='s' and Cod_Tipo = '" & Trim(Me.Txt_Tipo.Text) & "'"
                    Me.Txt_Destipo = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Me.txttipo2 = Trim(DevuelveCampo1(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneralRTPS
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_Tipo as 'Código', Descripción as 'Descripción',cod_rtps as 'cod_rtps' FROM Rh_Tipo_Parentesco WHERE flg_seleccionable='s' and Descripción LIKE '%" & Trim(Me.Txt_Destipo.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Cod_Tipo as 'Código', Descripción AS 'Descripción' ,cod_rtps as 'cod_rtps'FROM Rh_Tipo_Parentesco where flg_seleccionable='s' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos1
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Destipo = Trim(DESCRIPCION)
                        Me.txttipo2 = Trim(cod_rtps)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    DESCRIPCION = ""
    cod_rtps = ""
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_BAJA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT des_motivo_baja as 'Descripción' FROM  RH_Motivo_Baja_Derechohabiente WHERE flg_seleccionable='s' and cod_motivo_baja = '" & Trim(Me.txtcodbaja.Text) & "'"
                    Me.txtdescbaja = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_motivo_baja as 'Código', des_motivo_baja as 'Descripción' FROM RH_Motivo_Baja_Derechohabiente WHERE des_motivo_baja LIKE '%" & Trim(Me.txtdescbaja.Text) & "%'  and flg_seleccionable='s' ORDER BY des_motivo_baja"
                    Else
                        oTipo.sQuery = "SELECT cod_motivo_baja as 'Código', des_motivo_baja AS 'Descripción' FROM RH_Motivo_Baja_Derechohabiente where flg_seleccionable='s'  ORDER BY des_motivo_baja"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcodbaja = Trim(Codigo)
                        Me.txtdescbaja = Trim(DESCRIPCION)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_DOCUMENTO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT descripcion as 'Descripción',cod_tipdocide_rtps as 'cod_rtps' FROM  Rh_Tipo_Documentos_Identificacion WHERE flg_seleccionable='s' and cod_tipodocide = '" & Trim(Me.txtcodtipdoc.Text) & "'"
                    Me.TxtdescTipoDoc = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Me.txtdoc2 = Trim(DevuelveCampo1(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneralRTPS
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_tipodocide as 'Código', descripcion as 'Descripción',cod_tipdocide_rtps as 'cod_rtps'  FROM Rh_Tipo_Documentos_Identificacion WHERE descripcion LIKE '%" & Trim(Me.TxtdescTipoDoc.Text) & "%'  and flg_seleccionable='s' ORDER BY cod_tipodocide"
                    Else
                        oTipo.sQuery = "SELECT cod_tipodocide as 'Código', descripcion AS 'Descripción',cod_tipdocide_rtps as 'cod_rtps'  FROM Rh_Tipo_Documentos_Identificacion where flg_seleccionable='s'  ORDER BY cod_tipodocide"
                    End If
                    
                    oTipo.Cargar_Datos1
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcodtipdoc = Trim(Codigo)
                        Me.TxtdescTipoDoc = Trim(DESCRIPCION)
                        Me.txtdoc2 = Trim(cod_rtps)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    DESCRIPCION = ""
    cod_rtps = ""
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_NACIONALIDAD(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT descripcion as 'Descripción',cod_rtps as 'cod_rtps' FROM  CN_PAISES WHERE cod_pais = '" & Trim(Me.txtcodnacionalidad.Text) & "'"
                    Me.txtDescNacionalidad = Trim(DevuelveCampo(strSQL, cCONNECT))
                    Me.txtnac2 = Trim(DevuelveCampo1(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneralRTPS
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_pais as 'Código', descripcion as 'Descripción',cod_rtps as 'cod_rtps'  FROM CN_PAISES WHERE descripcion LIKE '%" & Trim(Me.txtDescNacionalidad.Text) & "%' ORDER BY cod_pais"
                    Else
                        oTipo.sQuery = "SELECT cod_pais as 'Código', descripcion AS 'Descripción',cod_rtps as 'cod_rtps'  FROM CN_PAISES ORDER BY cod_pais"
                    End If
                    
                    oTipo.Cargar_Datos1
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcodnacionalidad = Trim(Codigo)
                        Me.txtDescNacionalidad = Trim(DESCRIPCION)
                        Me.txtnac2 = Trim(cod_rtps)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    DESCRIPCION = ""
    cod_rtps = ""
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_ZONA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT des_zona as 'Descripción' FROM  TG_Zona WHERE cod_zona = '" & Trim(Me.txtCodZona.Text) & "'"
                    Me.txtDescZona = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_zona as 'Código', des_zona as 'Descripción' FROM TG_Zona WHERE des_zona LIKE '%" & Trim(Me.txtDescZona.Text) & "%' ORDER BY cod_zona"
                    Else
                        oTipo.sQuery = "SELECT cod_zona as 'Código', des_zona AS 'Descripción' FROM TG_Zona ORDER BY cod_zona"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCodZona = Trim(Codigo)
                        Me.txtDescZona = Trim(DESCRIPCION)
                       
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Public Sub BUSCA_TIPOVIA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT des_via as 'Descripción' FROM  TG_Via WHERE cod_via = '" & Trim(Me.TxtCodTipVia.Text) & "'"
                    Me.TxtDescTipVia = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_via as 'Código', des_via as 'Descripción' FROM TG_Via WHERE des_via LIKE '%" & Trim(Me.TxtDescTipVia.Text) & "%' ORDER BY cod_via"
                    Else
                        oTipo.sQuery = "SELECT cod_via as 'Código', des_vi AS 'Descripción' FROM TG_Via ORDER BY cod_via"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.TxtCodTipVia = Trim(Codigo)
                        Me.TxtDescTipVia = Trim(DESCRIPCION)
                       
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    Codigo = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA AFP"
End Sub

Private Sub DTPicker2_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
If KeyCode = vbKeyReturn Then
    KeyAscii = 0
    Check1.SetFocus
End If
End Sub

Private Sub Form_Load()
sautoriza = "N"
'DTPicker2.Value = Date
'DTPicker1.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub Txt_Apellidos_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Txt_Apellidos = UCase(Txt_Apellidos)
    Txt_Grado.SetFocus
End If

End Sub

Private Sub Txt_Destipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BUSCA_PARENTESCO (2)
    Txt_Apellidos.SetFocus
End If

End Sub

Private Sub Txt_Grado_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Txt_Grado = UCase(Txt_Grado)
    DTPicker1.SetFocus
End If

End Sub
Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Txt_Tipo <> "" Then
        BUSCA_PARENTESCO (1)
        
    Else
        BUSCA_PARENTESCO (2)
    End If
   ' Txt_Apellidos.SetFocus
End If

End Sub

Sub Grabar()
Dim sql As String
On Error GoTo hand
 
    sql = "Rh_Actualiza_Datos_Familiares '" & Saccion & "','" & scod_fabrica & "','" & stip_Trabajador & "','" & scod_trabajador & _
    "','" & Txt_Tipo & "','" & Sec & "','" & Txt_Apellidos & _
        "','" & Strabaja & "','" & SDepende & "','" & DTPicker1 & "','" & Txt_Grado & "','" & vusu & "','" & ComputerName & "','" & sautoriza & "','" & spdt & "','" & DTPicker2 & "'"
        
    Call ExecuteSQL(cCONNECT, sql)
    Unload Me
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "DATOS FAMILIARES"
End Sub


Private Sub txtcodbaja_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtcodbaja.Text <> "" Then
        BUSCA_BAJA (1)
        
    Else
        BUSCA_BAJA (2)
    End If
   ' Txt_Apellidos.SetFocus
End If
 
End Sub

Private Sub txtcodnacionalidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtcodnacionalidad.Text <> "" Then
        BUSCA_NACIONALIDAD (1)
        
    Else
        BUSCA_NACIONALIDAD (2)
    End If
   ' Txt_Apellidos.SetFocus
End If
End Sub

Private Sub txtcodtipdoc_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtcodtipdoc.Text <> "" Then
        BUSCA_DOCUMENTO (1)
        
    Else
        BUSCA_DOCUMENTO (2)
    End If
   ' Txt_Apellidos.SetFocus
End If
 
End Sub

Private Sub TxtCodTipVia_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If TxtCodTipVia.Text <> "" Then
        BUSCA_TIPOVIA (1)
        
    Else
        BUSCA_TIPOVIA (2)
    End If
   ' Txt_Apellidos.SetFocus
End If
End Sub

Private Sub txtCodZona_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtCodZona.Text <> "" Then
        BUSCA_ZONA (1)
        
    Else
        BUSCA_ZONA (2)
    End If
   ' Txt_Apellidos.SetFocus
End If
End Sub
