VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frm_MantePrestadoresServicios 
   Caption         =   "Mantenimiento Trabajadores de Servicios"
   ClientHeight    =   8895
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12600
   LinkTopic       =   "Form1"
   ScaleHeight     =   8895
   ScaleWidth      =   12600
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   240
      TabIndex        =   22
      Top             =   8160
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"frm_MantePrestadoresServicios.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   12255
      Begin VB.TextBox Txt_TipoPs 
         Height          =   285
         Left            =   3840
         TabIndex        =   15
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox Txt_DesPs 
         Height          =   285
         Left            =   4560
         TabIndex        =   14
         Top             =   720
         Width           =   1575
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   4560
         TabIndex        =   13
         Top             =   375
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3840
         MaxLength       =   3
         TabIndex        =   0
         Top             =   375
         Width           =   705
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   4800
         TabIndex        =   11
         Top             =   1440
         Width           =   3495
      End
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   3840
         MaxLength       =   5
         TabIndex        =   10
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   5115
         TabIndex        =   9
         Top             =   1095
         Width           =   3105
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   4275
         MaxLength       =   4
         TabIndex        =   8
         Top             =   1095
         Width           =   780
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   3840
         MaxLength       =   1
         TabIndex        =   7
         Top             =   1095
         Width           =   420
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Fabrica-TraPS"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Trabajador Pres.Serv"
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Centro Costo"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   1200
         Width           =   1455
      End
      Begin VB.CheckBox Chk_Cesados 
         Caption         =   "Cesados"
         Height          =   255
         Left            =   8520
         TabIndex        =   3
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox Txt_Cantidad 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   11400
         TabIndex        =   2
         Top             =   240
         Width           =   615
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   10560
         TabIndex        =   12
         Top             =   960
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador Pres.Serv :"
         Height          =   195
         Left            =   1800
         TabIndex        =   20
         Top             =   720
         Width           =   1950
      End
      Begin VB.Label Label2 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   1800
         TabIndex        =   19
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador Pres.Serv :"
         Height          =   195
         Left            =   1800
         TabIndex        =   18
         Top             =   1080
         Width           =   1590
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   1800
         TabIndex        =   17
         Top             =   360
         Width           =   570
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nº Trabajadores"
         Height          =   195
         Left            =   9720
         TabIndex        =   16
         Top             =   360
         Width           =   1155
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5655
      Left            =   120
      TabIndex        =   21
      Top             =   2280
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   9975
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frm_MantePrestadoresServicios.frx":0184
      Column(2)       =   "frm_MantePrestadoresServicios.frx":024C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frm_MantePrestadoresServicios.frx":02F0
      FormatStyle(2)  =   "frm_MantePrestadoresServicios.frx":0428
      FormatStyle(3)  =   "frm_MantePrestadoresServicios.frx":04D8
      FormatStyle(4)  =   "frm_MantePrestadoresServicios.frx":058C
      FormatStyle(5)  =   "frm_MantePrestadoresServicios.frx":0664
      FormatStyle(6)  =   "frm_MantePrestadoresServicios.frx":071C
      ImageCount      =   0
      PrinterProperties=   "frm_MantePrestadoresServicios.frx":07FC
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6435
      Top             =   8130
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frm_MantePrestadoresServicios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public Strsql As String
Dim sopcion As String






Private Sub Form_Load()

Dim sSeguridad  As String
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'FunctButt2.FunctionsUser = sSeguridad
sopcion = "1"



End Sub



Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "NUEVOPS"
  Load frmNuevoPrestadorServicio
  If Txtcod_Fabrica <> "" Then
   frmNuevoPrestadorServicio.Txtcod_Fabrica = Txtcod_Fabrica
   frmNuevoPrestadorServicio.TxtNom_Fabrica = TxtNom_Fabrica
  End If
  If Txt_TipoPs <> "" Then
   frmNuevoPrestadorServicio.Txt_TipoPs = Txt_TipoPs
   frmNuevoPrestadorServicio.Txt_DesPs = Txt_DesPs
  End If
  frmNuevoPrestadorServicio.Show 1
  mostrar
  
Case "ELIMINARPS"
  If GridEX1.RowCount = 0 Then Exit Sub
  If MsgBox("Esta Seguro de Eliminar este Prestador de Servicio", vbYesNo + vbInformation, "IMPORTANTE") = vbYes Then
    Strsql = "Rh_UpActualiza_PrestadorServicio '3','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("codigo").Index), 1) & "','','','','','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','','','','','','','','','','','','','','','0','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','',''"
    ExecuteSQL cCONNECT, Strsql
    mostrar
  End If
Case "MODIFICARPS"
    Dim frmModificaPrestadorServicio As New frmModificaPrestadorServicio
    If GridEX1.RowCount = 0 Then Exit Sub
    frmModificaPrestadorServicio.Txt_TipoPs = Txt_TipoPs
    frmModificaPrestadorServicio.Txt_DesPs = Txt_DesPs
    frmModificaPrestadorServicio.Txtcod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
    frmModificaPrestadorServicio.TxtNom_Fabrica = TxtNom_Fabrica
    frmModificaPrestadorServicio.Txt_Codigo_Trabajador = Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4)
    frmModificaPrestadorServicio.txt_ApTrabajador = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index)
    frmModificaPrestadorServicio.txt_AmTrabajador = GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index)
    frmModificaPrestadorServicio.txt_NoTrabajador = GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index)
     frmModificaPrestadorServicio.Caption = GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index) & " " & GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index) & " " & GridEX1.Value(GridEX1.Columns("Nombre_trabajador").Index)
    If GridEX1.Value(GridEX1.Columns("Fec_Nacimiento").Index) <> "NULL" Then
        frmModificaPrestadorServicio.dtpFechaNacimiento = GridEX1.Value(GridEX1.Columns("Fec_Nacimiento").Index)
    End If
    frmModificaPrestadorServicio.Txt_CodBanco = GridEX1.Value(GridEX1.Columns("Cod_Banco_Deposito").Index)
    frmModificaPrestadorServicio.Txt_Banco = GridEX1.Value(GridEX1.Columns("Banco_Deposito").Index)
    frmModificaPrestadorServicio.Txt_Cuspp = GridEX1.Value(GridEX1.Columns("Cod_Cuspp").Index)
   frmModificaPrestadorServicio.DTPFechaAfp = GridEX1.Value(GridEX1.Columns("fec_Afiliacion_AFP").Index)
    
    frmModificaPrestadorServicio.Txt_Cuenta = GridEX1.Value(GridEX1.Columns("Cod_Cuenta_Deposito").Index)
    frmModificaPrestadorServicio.Txt_Tipo = GridEX1.Value(GridEX1.Columns("Cod_TipoDocIde").Index)
    frmModificaPrestadorServicio.Txt_Documento = GridEX1.Value(GridEX1.Columns("Tipo_Documento").Index)
    frmModificaPrestadorServicio.Txt_Numero = GridEX1.Value(GridEX1.Columns("Nro_DocIde").Index)
    frmModificaPrestadorServicio.Txt_Centro = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Cencost").Index))
    frmModificaPrestadorServicio.Txt_Descosto = RTrim(GridEX1.Value(GridEX1.Columns("Costo").Index))
    frmModificaPrestadorServicio.scod_fabrica = GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index)
    frmModificaPrestadorServicio.Txt_Codigo = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Afp").Index))
    frmModificaPrestadorServicio.txtDescripcion = RTrim(GridEX1.Value(GridEX1.Columns("Afp").Index))
    frmModificaPrestadorServicio.Txt_Autogenerado = RTrim(GridEX1.Value(GridEX1.Columns("autogenerado").Index))
    
    frmModificaPrestadorServicio.Txt_Adelanto_Quincena = GridEX1.Value(GridEX1.Columns("Sueldo_Opcional").Index)
    
    frmModificaPrestadorServicio.Txt_Cargo = RTrim(GridEX1.Value(GridEX1.Columns("Cargo").Index))
    frmModificaPrestadorServicio.Txt_Codcargo = RTrim(GridEX1.Value(GridEX1.Columns("cod_Ocupacion").Index))
    
    frmModificaPrestadorServicio.SAfp = RTrim(GridEX1.Value(GridEX1.Columns("flg_Afp").Index))
    frmModificaPrestadorServicio.SSnp = RTrim(GridEX1.Value(GridEX1.Columns("flg_snp").Index))
    
    If frmModificaPrestadorServicio.SSnp = "S" Then
        frmModificaPrestadorServicio.Fra_Cuspp.Visible = False
        frmModificaPrestadorServicio.Opt_Afp.Value = False
        frmModificaPrestadorServicio.Opt_Snp.Value = True
    End If
    
    If frmModificaPrestadorServicio.SAfp = "S" Then
        frmModificaPrestadorServicio.Fra_Cuspp.Visible = True
        frmModificaPrestadorServicio.Opt_Afp.Value = True
        frmModificaPrestadorServicio.Opt_Snp.Value = False
    End If
    
    frmModificaPrestadorServicio.Txt_CodBanco_cts = GridEX1.Value(GridEX1.Columns("Cod_Banco_Deposito_cts").Index)
    frmModificaPrestadorServicio.Txt_Banco_cts = GridEX1.Value(GridEX1.Columns("Banco_cts").Index)
    frmModificaPrestadorServicio.Txt_Cuenta_cts = GridEX1.Value(GridEX1.Columns("Cod_Cuenta_Cts").Index)
    BuscaCombo GridEX1.Value(GridEX1.Columns("Cod_Moneda").Index), 1, frmModificaPrestadorServicio.Cbo_Moneda
    BuscaCombo GridEX1.Value(GridEX1.Columns("Codigo_categoria").Index), 1, frmModificaPrestadorServicio.Cbo_Categoria
    BuscaCombo GridEX1.Value(GridEX1.Columns("CodTipoTraba").Index), 1, frmModificaPrestadorServicio.Cbo_Condicion
    
    If GridEX1.Value(GridEX1.Columns("flg_familia").Index) = "S" Then
            frmModificaPrestadorServicio.Chk_Familia.Value = 1
    Else
            frmModificaPrestadorServicio.Chk_Familia.Value = 0
    End If
    
    If GridEX1.Value(GridEX1.Columns("Flg_Scrt").Index) = "S" Then
            frmModificaPrestadorServicio.optSiSctrSalud = True
            frmModificaPrestadorServicio.frmSctrSalud.Visible = True
            'frmModificaPrestadorServicio.CHK_SCRT.Value = 1
    Else
            frmModificaPrestadorServicio.optNoSctrSalud = True
    End If
    
    frmModificaPrestadorServicio.fabrica = Txtcod_Fabrica.Text
    frmModificaPrestadorServicio.fabrica_desc = TxtNom_Fabrica.Text
    
    If GridEX1.Value(GridEX1.Columns("sexo").Index) = "M" Then
        frmModificaPrestadorServicio.optMasculino = True
        frmModificaPrestadorServicio.optFemenino = False
    ElseIf GridEX1.Value(GridEX1.Columns("sexo").Index) = "F" Then
        frmModificaPrestadorServicio.optMasculino = False
        frmModificaPrestadorServicio.optFemenino = True
    Else
        frmModificaPrestadorServicio.optMasculino = False
        frmModificaPrestadorServicio.optFemenino = False
    End If
    
    If GridEX1.Value(GridEX1.Columns("flg_funcionario").Index) = "S" Then
        frmModificaPrestadorServicio.Option1.Value = True
        frmModificaPrestadorServicio.Option2.Value = False
    Else
        frmModificaPrestadorServicio.Option1.Value = False
        frmModificaPrestadorServicio.Option2.Value = True
    End If
'------------------------------------------------------------------------------------------
'------------------------------------------------------------------------------------------
'-------------------------------------  Nuevos Campos -------------------------------------
'------------------------------------------------------------------------------------------

    frmModificaPrestadorServicio.txtCodSctrSalud = RTrim(GridEX1.Value(GridEX1.Columns("Cod_SCTR_Salud").Index))
    frmModificaPrestadorServicio.txtDesSctrSalud = RTrim(GridEX1.Value(GridEX1.Columns("Des_SCTR_Salud").Index))

    frmModificaPrestadorServicio.txtCodNacionalidad = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Pais").Index))
    frmModificaPrestadorServicio.txtDesNacionalidad = RTrim(GridEX1.Value(GridEX1.Columns("DescripcionPais").Index))

    frmModificaPrestadorServicio.txtCodNivelEducativo = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Nivel_Educativo").Index))
    frmModificaPrestadorServicio.txtDesNivelEducativo = RTrim(GridEX1.Value(GridEX1.Columns("DescripcionNEducativo").Index))

    frmModificaPrestadorServicio.txtCodModalidadContrato = RTrim(GridEX1.Value(GridEX1.Columns("Mod_Contrato").Index))
    frmModificaPrestadorServicio.txtDesModalidadContrato = RTrim(GridEX1.Value(GridEX1.Columns("Des_Modalidad").Index))

    frmModificaPrestadorServicio.txtCodVia = RTrim(GridEX1.Value(GridEX1.Columns("cod_via").Index))
    frmModificaPrestadorServicio.txtDesVia = RTrim(GridEX1.Value(GridEX1.Columns("des_via").Index))

    frmModificaPrestadorServicio.txtNombreVia = RTrim(GridEX1.Value(GridEX1.Columns("Nombre_domicilio").Index))
    frmModificaPrestadorServicio.txtNumeroVia = RTrim(GridEX1.Value(GridEX1.Columns("Numero_Domicilio").Index))
    frmModificaPrestadorServicio.txtInterior = RTrim(GridEX1.Value(GridEX1.Columns("Interior_Domicilio").Index))

'optAfiliadoEps
    frmModificaPrestadorServicio.txtCodTipoZona = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Zona").Index))
    frmModificaPrestadorServicio.txtDesTipoZona = RTrim(GridEX1.Value(GridEX1.Columns("Des_Zona").Index))

    frmModificaPrestadorServicio.txtNombreZona = RTrim(GridEX1.Value(GridEX1.Columns("Nom_Zona_Domicilio").Index))
    frmModificaPrestadorServicio.txtReferencia = RTrim(GridEX1.Value(GridEX1.Columns("Referencia_Domicilio").Index))

    frmModificaPrestadorServicio.txtCodDistritoDomicilio = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Ubigeo").Index))
    frmModificaPrestadorServicio.txtDesDistritoDomicilio = RTrim(GridEX1.Value(GridEX1.Columns("DescripcionUbigeo").Index))
 
    frmModificaPrestadorServicio.txtCodTipoCuenta = RTrim(GridEX1.Value(GridEX1.Columns("Tipo_Cuenta_Deposito").Index))
    frmModificaPrestadorServicio.txtDesTipoCuenta = RTrim(GridEX1.Value(GridEX1.Columns("Des_Cuenta_Deposito").Index))
    
    frmModificaPrestadorServicio.txtCodTipoRemuneracion = RTrim(GridEX1.Value(GridEX1.Columns("Tip_Remuneracion").Index))
    frmModificaPrestadorServicio.txtDesTipoRemuneracion = RTrim(GridEX1.Value(GridEX1.Columns("Des_Remuneracion").Index))
           
    frmModificaPrestadorServicio.txtCodClaseTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("cod_clase_trabajador").Index))
    frmModificaPrestadorServicio.txtDesClaseTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("Des_clase_trabajador").Index))
       
    frmModificaPrestadorServicio.txtCodClaseTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("cod_clase_trabajador").Index))
    frmModificaPrestadorServicio.txtDesClaseTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("Des_clase_trabajador").Index))
    
    If GridEX1.Value(GridEX1.Columns("Flg_Scrt").Index) = "S" Then
        frmModificaPrestadorServicio.optSiSctrSalud.Value = True
    Else
        frmModificaPrestadorServicio.optNoSctrSalud.Value = True
    End If
 
    frmModificaPrestadorServicio.txtCodSctrSalud = RTrim(GridEX1.Value(GridEX1.Columns("cod_sctr_salud").Index))
    frmModificaPrestadorServicio.txtDesSctrSalud = RTrim(GridEX1.Value(GridEX1.Columns("Des_SCTR_Salud").Index))
 
    If GridEX1.Value(GridEX1.Columns("Flg_SCTR_Pension").Index) = "S" Then
        frmModificaPrestadorServicio.optSiSCTRPension.Value = True
    Else
        frmModificaPrestadorServicio.optNoSCTRPension.Value = True
    End If
 
    frmModificaPrestadorServicio.txtCodSctrPension = RTrim(GridEX1.Value(GridEX1.Columns("Cod_SCTR_Pension").Index))
    frmModificaPrestadorServicio.txtDesSctrPension = RTrim(GridEX1.Value(GridEX1.Columns("Des_SCTR_Pension").Index))
  
    If GridEX1.Value(GridEX1.Columns("Flg_Pensionista").Index) = "S" Then
        frmModificaPrestadorServicio.optTrabajadorPensionista.Value = True
    Else
        frmModificaPrestadorServicio.optNoTrabajadorPensionista.Value = True
    End If
 
    frmModificaPrestadorServicio.txtCodTipoPension = RTrim(GridEX1.Value(GridEX1.Columns("cod_TipoPension").Index))
    frmModificaPrestadorServicio.txtDesTipoPension = RTrim(GridEX1.Value(GridEX1.Columns("Des_TipoPension").Index))
   
 
    If GridEX1.Value(GridEX1.Columns("Flg_Situacion_Eps").Index) = "S" Then
        frmModificaPrestadorServicio.optAfiliadoEps.Value = True
    Else
        frmModificaPrestadorServicio.optNoAfiliadoEps.Value = True
    End If
    frmModificaPrestadorServicio.txtCodSituacionEps = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Situacion_EPS").Index))
    frmModificaPrestadorServicio.txtDesSituacionEps = RTrim(GridEX1.Value(GridEX1.Columns("Des_Situacion_EPS").Index))

'txtCodEps
    If GridEX1.Value(GridEX1.Columns("Flg_ESSALUD_Vida").Index) = "S" Then
        frmModificaPrestadorServicio.optEsSaludVida.Value = True
    Else
        frmModificaPrestadorServicio.optNoEsSaludVida.Value = True
    End If

    If GridEX1.Value(GridEX1.Columns("Flg_Sindicalizado").Index) = "S" Then
        frmModificaPrestadorServicio.optSiSindicalizado.Value = True
    Else
        frmModificaPrestadorServicio.optNoSindicalizado.Value = True
    End If
    
    frmModificaPrestadorServicio.txtCodRegPensi = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Regimen_Pensionario").Index))
    frmModificaPrestadorServicio.txtDesRegPensi = RTrim(GridEX1.Value(GridEX1.Columns("Des_Regimen_Pensionario").Index))
        
    frmModificaPrestadorServicio.txtCodDistritoMuni = RTrim(GridEX1.Value(GridEX1.Columns("Cod_UbigeoM").Index))
    frmModificaPrestadorServicio.txtDesDistritoMuni = RTrim(GridEX1.Value(GridEX1.Columns("DescripcionUbigeoM").Index))
    
    frmModificaPrestadorServicio.txtCodTipoTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Tipo_Trabajador").Index))
    frmModificaPrestadorServicio.txtDesTipoTrabajador = RTrim(GridEX1.Value(GridEX1.Columns("Des_Tipo_Trabajador").Index))
    
    
    If GridEX1.Value(GridEX1.Columns("Flg_Discapacitado").Index) = "S" Then
        frmModificaPrestadorServicio.optSiDiscapasitado.Value = True
    Else
        frmModificaPrestadorServicio.optNoDiscapasitado.Value = True
    End If
        
    
    frmModificaPrestadorServicio.txtCodEps = RTrim(GridEX1.Value(GridEX1.Columns("Cod_eps").Index))
    frmModificaPrestadorServicio.txtDesEps = RTrim(GridEX1.Value(GridEX1.Columns("Des_eps").Index))
        

    frmModificaPrestadorServicio.txtEmail = RTrim(GridEX1.Value(GridEX1.Columns("email").Index))
''''''NN
    frmModificaPrestadorServicio.txtNumeroContrato = RTrim(GridEX1.Value(GridEX1.Columns("Num_Contrato").Index))
    
    If GridEX1.Value(GridEX1.Columns("Flg_Status_Contrato").Index) = "T" Then
        frmModificaPrestadorServicio.optStatusContratoT.Value = True
    Else
        frmModificaPrestadorServicio.optStatusContratoV.Value = True
    End If
    frmModificaPrestadorServicio.dtpFechaIngresoLinea = GridEX1.Value(GridEX1.Columns("Fec_Ingreso_Linea").Index)
    frmModificaPrestadorServicio.dtpFechaLiquidacion = GridEX1.Value(GridEX1.Columns("Fecha_Liquidacion").Index)
    
    If GridEX1.Value(GridEX1.Columns("Flg_Domiciliado_Pais").Index) = "S" Then
        frmModificaPrestadorServicio.optDomiciliadoPaisSi.Value = True
    Else
        frmModificaPrestadorServicio.optDomiciliadoPaisNO.Value = True
    End If
    
    
    frmModificaPrestadorServicio.txtTelefonos = GridEX1.Value(GridEX1.Columns("telefonos").Index)
    frmModificaPrestadorServicio.txtCodEstadoCivil = GridEX1.Value(GridEX1.Columns("Cod_EstadoCivil").Index)
    frmModificaPrestadorServicio.txtDesEstadoCivil = GridEX1.Value(GridEX1.Columns("Des_EstadoCivil").Index)
    frmModificaPrestadorServicio.Show 1
    
    mostrar
    
    

Case "SALIR"
  Unload Me
  
End Select
End Sub

Private Sub Option3_Click()
sopcion = "3"
Txtcod_Fabrica.SetFocus
End Sub

Private Sub Option2_Click()
sopcion = "2"
Txtcod_Fabrica.SetFocus
End Sub

Private Sub Option1_Click()
sopcion = "1"
TxtTip_Trabajador = ""
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
Txtcod_Fabrica.SetFocus
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "BUSCAR"
    mostrar
End Select
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    If Txt_Centro.Text = "" Then
        BuscaCosto 2
    End If
    FunctButt1.SetFocus
End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
    FunctButt1.SetFocus
End If
End Sub

Private Sub Txt_DesPs_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_DesPs.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(1)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(2)
        End If
    End If

End Sub

Private Sub Txt_TipoPs_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_TipoPs.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(1)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(3)
        End If
    End If
End Sub



Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
         Txt_TipoPs.SetFocus
    End If
End If

End Sub


Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    Strsql = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: Strsql = Strsql & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: Strsql = Strsql & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = Strsql
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
                                    
        Case 1, 2, 3:
                    Dim oTipo As New frmBusqGeneral3
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 1 Then
                        oTipo.sQuery = "SELECT Tip_Trabajador_Prest_Servicio as Codigo, Des_Trabajador_Prest_Servicio as Descripcion FROM  TG_TipoTrab_Prest_Servicio"
                    ElseIf Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Trabajador_Prest_Servicio as Codigo, Des_Trabajador_Prest_Servicio as Descripcion FROM TG_TipoTrab_Prest_Servicio WHERE Des_Trabajador_Prest_Servicio LIKE '%" & Trim(Me.Txt_DesPs.Text) & "%' ORDER BY Descripción"
                    ElseIf Tipo = 3 Then
                        oTipo.sQuery = "SELECT Tip_Trabajador_Prest_Servicio as Codigo, Des_Trabajador_Prest_Servicio AS Descripcion FROM TG_TipoTrab_Prest_Servicio WHERE Tip_Trabajador_Prest_Servicio LIKE '%" & Trim(Me.Txt_TipoPs.Text) & "%' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.gexLista.Columns("Codigo").Width = 1400
                    oTipo.gexLista.Columns("Descripcion").Width = 5000
                    
                    If oTipo.gexLista.RowCount > 1 Then
                        oTipo.Show vbModal
                    Else
                        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
                        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
                    End If
                    If Codigo <> "" Then
                        Me.Txt_TipoPs = Trim(Codigo)
                        Me.Txt_DesPs = Trim(Descripcion)
                    Else
                        Me.Txt_TipoPs = ""
                        Me.Txt_DesPs = ""
                    End If
                    If Option1 = True Then FunctButt1.SetFocus
                    Unload oTipo
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub


Sub mostrar()

On Error GoTo Fin

Strsql = "rh_Muestra_Prestadores_Servicios '" & sopcion & "','" & Txtcod_Fabrica & "','" & Txt_TipoPs & "','" & Txt_Centro & "','" & vusu & "','" & TxtTip_Trabajador & "','" & TxtCod_Trabajador & "','" & IIf(Chk_Cesados, "S", "N") & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
GridEX1.SetFocus
'
'GridEX1.Columns("Cod_Fabrica").Width = 0
'GridEX1.Columns("Cod_CENCOST").Width = 0
'GridEX1.Columns("Cod_afp").Width = 0
'GridEX1.Columns("Cod_Banco_Deposito").Width = 0
'GridEX1.Columns("Cod_Banco_Deposito_Cts").Width = 0
'GridEX1.Columns("Cod_TipoDocIde").Width = 0
'GridEX1.Columns("Cod_Ocupacion").Width = 0
'GridEX1.Columns("Codigo_categoria").Width = 0
'
'
'GridEX1.FrozenColumns = 6
'
'GridEX1.Columns("Codigo").Width = 650
'GridEX1.Columns("Codigo").Caption = "Codigo"
'GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Apellido_Paterno").Width = 1200
'GridEX1.Columns("Apellido_Paterno").Caption = "Apel Paterno"
'GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("Apellido_Materno").Width = 1200
'GridEX1.Columns("Apellido_Materno").Caption = "Apel Materno"
'GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Nombre_Trabajador").Width = 1500
'GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
'GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("Fec_Ingreso").Width = 1150
'GridEX1.Columns("Fec_Ingreso").Caption = "FecIngreso"
'GridEX1.Columns("Fec_Ingreso").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("Fec_Cese").Width = 1150
'GridEX1.Columns("Fec_Cese").Caption = "Fec_Cese"
'GridEX1.Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("AFP").Width = 1200
'GridEX1.Columns("AFP").Caption = "AFP"
'GridEX1.Columns("AFP").HeaderAlignment = jgexAlignCenter
'
'
'GridEX1.Columns("Costo").Width = 2000
'GridEX1.Columns("Costo").Caption = "Centro Costo"
'GridEX1.Columns("Costo").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Flg_Snp").Width = 500
'GridEX1.Columns("Flg_Snp").Caption = "SNP"
'GridEX1.Columns("Flg_Snp").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("FLG_AFP").Width = 500
'GridEX1.Columns("FLG_AFP").Caption = "AFP"
'GridEX1.Columns("FLG_AFP").HeaderAlignment = jgexAlignCenter
'
'GridEX1.Columns("Condicion").Width = 1500
'GridEX1.Columns("Condicion").Caption = "Condicion"
'GridEX1.Columns("Condicion").HeaderAlignment = jgexAlignCenter
'
Txt_Cantidad = GridEX1.Value(GridEX1.Columns("Trabajadores").Index)
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    FunctButt1.SetFocus
End If
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select Tip_Trabajador_Prest_Servicio as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from TG_Personal_Prestadores_Servicios where Tip_Trabajador_Prest_Servicio ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select Tip_Trabajador_Prest_Servicio as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from TG_Personal_Prestadores_Servicios where Tip_Trabajador_Prest_Servicio like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
Else
    oTipo.sQuery = "select Tip_Trabajador_Prest_Servicio as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from TG_Personal_Prestadores_Servicios where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & Txtcod_Fabrica & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub


Public Sub BuscaCosto(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
Dim rstAux As ADODB.Recordset
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    'strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "'"
      Strsql = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Txtcod_Fabrica & "'"

    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = Strsql
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 1000
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Centro = Trim(rstAux!cod_Cencost)
            Txt_Centro.Tag = Trim(rstAux!cod_Cencost)
            Txt_Descosto = Trim(rstAux!Descripcion)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Centro De costo (" & Opcion & ")"
End Sub

