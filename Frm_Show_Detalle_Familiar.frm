VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Show_Detalle_Familiar 
   Caption         =   "Datos Familiares"
   ClientHeight    =   3675
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3675
   ScaleWidth      =   10560
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9375
      Begin GridEX20.GridEX GridEX1 
         Height          =   3255
         Left            =   50
         TabIndex        =   1
         Top             =   240
         Width           =   9255
         _ExtentX        =   16325
         _ExtentY        =   5741
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Show_Detalle_Familiar.frx":0000
         Column(2)       =   "Frm_Show_Detalle_Familiar.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Show_Detalle_Familiar.frx":016C
         FormatStyle(2)  =   "Frm_Show_Detalle_Familiar.frx":02A4
         FormatStyle(3)  =   "Frm_Show_Detalle_Familiar.frx":0354
         FormatStyle(4)  =   "Frm_Show_Detalle_Familiar.frx":0408
         FormatStyle(5)  =   "Frm_Show_Detalle_Familiar.frx":04E0
         FormatStyle(6)  =   "Frm_Show_Detalle_Familiar.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Show_Detalle_Familiar.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2910
      Left            =   9360
      TabIndex        =   2
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   5133
      Custom          =   $"Frm_Show_Detalle_Familiar.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_Show_Detalle_Familiar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_fabrica As String
Public stip_trabajador As String
Public scod_trabajador As String
Public Sdestrabajador As String

Public Scod_via As String
Public Sdes_via As String
Public Snombre_domicilio As String
Public Snumero_domicilio  As String
Public Sinterior_domicilio  As String
Public Scod_zona  As String
Public Sdes_zona  As String
Public Snom_zona_domicilio  As String
Public Sreferencia_domicilio  As String
Public Scod_ubigeo1  As String
Public Sdes_ubigeo1  As String

Public TipDocumento As String
Public NroDocumento As String

Private Sub Form_Load()
'Dim sSeguridad  As String
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

'FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        Frm_MantenimientoFamiliar.Txt_Codigo_Trabajador = stip_trabajador + scod_trabajador
        Frm_MantenimientoFamiliar.Txt_Trabajador = Sdestrabajador
        Frm_MantenimientoFamiliar.scod_fabrica = scod_fabrica
        Frm_MantenimientoFamiliar.stip_trabajador = stip_trabajador
        Frm_MantenimientoFamiliar.scod_trabajador = scod_trabajador
        
        Frm_MantenimientoFamiliar.codTipVia = Scod_via
        'Frm_MantenimientoFamiliar.TxtDescTipVia = Sdes_via
        Frm_MantenimientoFamiliar.nombreVia = Snombre_domicilio
        Frm_MantenimientoFamiliar.numeroVia = Snumero_domicilio
        Frm_MantenimientoFamiliar.numeroInterior = Sinterior_domicilio
        Frm_MantenimientoFamiliar.tipoZona = Scod_zona
        Frm_MantenimientoFamiliar.nombreZona = Snom_zona_domicilio
        Frm_MantenimientoFamiliar.referencia = Sreferencia_domicilio
        Frm_MantenimientoFamiliar.codUbigeoDomicilio = Scod_ubigeo1

        Frm_MantenimientoFamiliar.TxtCodTipVia = Scod_via
        Frm_MantenimientoFamiliar.txtVia = Snombre_domicilio
        Frm_MantenimientoFamiliar.txtNumVia = Snumero_domicilio
        Frm_MantenimientoFamiliar.TxtInt = Sinterior_domicilio
        Frm_MantenimientoFamiliar.txtCodZona = Scod_zona
        Frm_MantenimientoFamiliar.txtnomzona = Snom_zona_domicilio
        Frm_MantenimientoFamiliar.txtrefe = Sreferencia_domicilio
        Frm_MantenimientoFamiliar.txtubiDomicilio = Scod_ubigeo1
        
        Frm_MantenimientoFamiliar.Sec = 0
        Frm_MantenimientoFamiliar.Saccion = "I"
        
        'Frm_MantenimientoFamiliar
        
        Frm_MantenimientoFamiliar.Show 1
        FAMILIARES
       
    
    Case "MODIFICAR"
         If GridEX1.RowCount = 0 Then Exit Sub
        Frm_MantenimientoFamiliar.Saccion = "U"
        Frm_MantenimientoFamiliar.Sec = Trim(GridEX1.Value(GridEX1.Columns("Sec").Index))
        Frm_MantenimientoFamiliar.Txt_Codigo_Trabajador = Trim(stip_trabajador + scod_trabajador)
        Frm_MantenimientoFamiliar.Txt_Trabajador = Trim(Sdestrabajador)
        Frm_MantenimientoFamiliar.scod_fabrica = Trim(scod_fabrica)
        Frm_MantenimientoFamiliar.stip_trabajador = Trim(stip_trabajador)
        Frm_MantenimientoFamiliar.scod_trabajador = Trim(scod_trabajador)
        Frm_MantenimientoFamiliar.Txt_Tipo = Trim(GridEX1.Value(GridEX1.Columns("Cod_Tipo").Index))
        Frm_MantenimientoFamiliar.txtPartidaMatri = Trim(GridEX1.Value(GridEX1.Columns("PartidaMatrimonio").Index))
        If Frm_MantenimientoFamiliar.Txt_Tipo = "04" Then
            Frm_MantenimientoFamiliar.lbPartidaMatri.Visible = True
            Frm_MantenimientoFamiliar.txtPartidaMatri.Visible = True
        Else
            Frm_MantenimientoFamiliar.lbPartidaMatri.Visible = False
            Frm_MantenimientoFamiliar.txtPartidaMatri.Visible = False
        End If
        Frm_MantenimientoFamiliar.Txt_Destipo = Trim(GridEX1.Value(GridEX1.Columns("Parentesco").Index))
        Frm_MantenimientoFamiliar.Txt_Grado = Trim(GridEX1.Value(GridEX1.Columns("Grado_Instruccion").Index))
        Frm_MantenimientoFamiliar.txtnomzona = Trim(GridEX1.Value(GridEX1.Columns("Nom_Zona_Domicilio").Index))
        

                        
        If GridEX1.Value(GridEX1.Columns("Trabaja_Empresa").Index) = "SI" Then
            Frm_MantenimientoFamiliar.Check1.Value = 1
        Else
            Frm_MantenimientoFamiliar.Check1.Value = 0
        End If
        
        If GridEX1.Value(GridEX1.Columns("Dependiente").Index) = "SI" Then
            Frm_MantenimientoFamiliar.Check2.Value = 1
        Else
            Frm_MantenimientoFamiliar.Check2.Value = 0
        End If
        
        If GridEX1.Value(GridEX1.Columns("Autorizado").Index) = "S" Then
            Frm_MantenimientoFamiliar.Check3.Value = 1
        Else
            Frm_MantenimientoFamiliar.Check3.Value = 0
        End If
        
        If GridEX1.Value(GridEX1.Columns("Pdt").Index) = "S" Then
            Frm_MantenimientoFamiliar.Chk_Pdt.Value = 1
        Else
            Frm_MantenimientoFamiliar.Chk_Pdt.Value = 0
        End If
        
        If GridEX1.Value(GridEX1.Columns("Cod_Tipo").Index) = "06" Then
            Frm_MantenimientoFamiliar.txtcartamedica.Text = GridEX1.Value(GridEX1.Columns("Num_Carta_Atencion_Medica").Index)
            Frm_MantenimientoFamiliar.txtcartamedica.Visible = True
            Frm_MantenimientoFamiliar.Label11.Visible = True
        End If
        
        If GridEX1.Value(GridEX1.Columns("Cod_Tipo").Index) = "06" And GridEX1.Value(GridEX1.Columns("Tipo_DocPater").Index) = "1" Then
            Frm_MantenimientoFamiliar.opt1.Value = 1
            Frm_MantenimientoFamiliar.txttipDicPat.Text = GridEX1.Value(GridEX1.Columns("Desc_DocPater").Index)
            Frm_MantenimientoFamiliar.frmtipoPaternidad.Visible = True
        End If
        If GridEX1.Value(GridEX1.Columns("Cod_Tipo").Index) = "06" And GridEX1.Value(GridEX1.Columns("Tipo_DocPater").Index) = "2" Then
            Frm_MantenimientoFamiliar.opt2.Value = 1
            Frm_MantenimientoFamiliar.txttipDicPat.Text = GridEX1.Value(GridEX1.Columns("Desc_DocPater").Index)
            Frm_MantenimientoFamiliar.frmtipoPaternidad.Visible = True
        End If
        If GridEX1.Value(GridEX1.Columns("Cod_Tipo").Index) = "06" And GridEX1.Value(GridEX1.Columns("Tipo_DocPater").Index) = "3" Then
            Frm_MantenimientoFamiliar.opt5.Value = 1
            Frm_MantenimientoFamiliar.txttipDicPat.Text = GridEX1.Value(GridEX1.Columns("Desc_DocPater").Index)
            Frm_MantenimientoFamiliar.frmtipoPaternidad.Visible = True
        End If
        
        Frm_MantenimientoFamiliar.inpFec_Nac.Text = FixNulos(Trim(GridEX1.Value(GridEX1.Columns("Fec_Nacimiento").Index)), vbString)
        
        If IsNull(GridEX1.Value(GridEX1.Columns("Fecha_Ingreso").Index)) Then
        Frm_MantenimientoFamiliar.inpFec_Ing.Text = Trim(" ")
        Else
        Frm_MantenimientoFamiliar.inpFec_Ing.Text = Trim(GridEX1.Value(GridEX1.Columns("Fecha_Ingreso").Index))
        End If
        
        'Frm_MantenimientoFamiliar.inpFec_Ing.Text = GridEX1.Value(GridEX1.Columns("Fecha_Ingreso").Index)
        Frm_MantenimientoFamiliar.txtcodtipdoc = Trim(GridEX1.Value(GridEX1.Columns("Cod_TipoDocIde").Index))
        Frm_MantenimientoFamiliar.Txt_NumeroDoc = Trim(GridEX1.Value(GridEX1.Columns("Nro_DocIde").Index))
        Frm_MantenimientoFamiliar.txtapell_pat = Trim(GridEX1.Value(GridEX1.Columns("Apellido_Paterno").Index))
        Frm_MantenimientoFamiliar.txtapell_mat = Trim(GridEX1.Value(GridEX1.Columns("Apellido_Materno").Index))
        Frm_MantenimientoFamiliar.Txt_Nombre = Trim(GridEX1.Value(GridEX1.Columns("Nombre_Trabajador").Index))
        
        If GridEX1.Value(GridEX1.Columns("Sexo").Index) = "M" Then
            Frm_MantenimientoFamiliar.optsexo(0).Value = True
        Else
            Frm_MantenimientoFamiliar.optsexo(1).Value = True
        End If
        
        'Frm_MantenimientoFamiliar.scartaatension = GridEX1.Value(GridEX1.Columns("Tipo_Docum_Asociado").Index)
        Frm_MantenimientoFamiliar.txtcartamedica = Trim(GridEX1.Value(GridEX1.Columns("Num_Carta_Atencion_Medica").Index))
        
        If GridEX1.Value(GridEX1.Columns("Flg_Status_Activo").Index) = "A" Then
            Frm_MantenimientoFamiliar.optestado(0).Value = True
        Else
            Frm_MantenimientoFamiliar.optestado(1).Value = True
        End If
        
        Frm_MantenimientoFamiliar.txtcodbaja = Trim(GridEX1.Value(GridEX1.Columns("Cod_Motivo_Baja").Index))
        
        If IsNull(GridEX1.Value(GridEX1.Columns("Fec_Baja").Index)) Then
        Frm_MantenimientoFamiliar.inpFec_Baja.Text = Trim(" ")
        Else
        Frm_MantenimientoFamiliar.inpFec_Baja.Text = Trim(GridEX1.Value(GridEX1.Columns("Fec_Baja").Index))
        End If
        
        'Frm_MantenimientoFamiliar.inpFec_Baja.Text = GridEX1.Value(GridEX1.Columns("Fec_Baja").Index)
        Frm_MantenimientoFamiliar.txtresolucionElectoral = Trim(GridEX1.Value(GridEX1.Columns("Num_Resolucion_Directoral").Index))
        
        If GridEX1.Value(GridEX1.Columns("Flg_Domicilia_con_Trabajador").Index) = "S" Then
            Frm_MantenimientoFamiliar.Option4.Value = True
            Frm_MantenimientoFamiliar.frDomicilio.Visible = False
            
            Frm_MantenimientoFamiliar.codTipVia = Scod_via
            'Frm_MantenimientoFamiliar.TxtDescTipVia = Sdes_via
            Frm_MantenimientoFamiliar.nombreVia = Snombre_domicilio
            Frm_MantenimientoFamiliar.numeroVia = Snumero_domicilio
            Frm_MantenimientoFamiliar.numeroInterior = Sinterior_domicilio
            Frm_MantenimientoFamiliar.tipoZona = Scod_zona
            Frm_MantenimientoFamiliar.nombreZona = Snom_zona_domicilio
            Frm_MantenimientoFamiliar.referencia = Sreferencia_domicilio
            Frm_MantenimientoFamiliar.codUbigeoDomicilio = Scod_ubigeo1
    
            Frm_MantenimientoFamiliar.TxtCodTipVia = Scod_via
            Frm_MantenimientoFamiliar.txtVia = Snombre_domicilio
            Frm_MantenimientoFamiliar.txtNumVia = Snumero_domicilio
            Frm_MantenimientoFamiliar.TxtInt = Sinterior_domicilio
            Frm_MantenimientoFamiliar.txtCodZona = Scod_zona
            Frm_MantenimientoFamiliar.txtnomzona = Snom_zona_domicilio
            Frm_MantenimientoFamiliar.txtrefe = Sreferencia_domicilio
            Frm_MantenimientoFamiliar.txtubiDomicilio = Scod_ubigeo1
    
            
            
        Else
            Frm_MantenimientoFamiliar.Option3.Value = True
            Frm_MantenimientoFamiliar.frDomicilio.Visible = True
            
            Frm_MantenimientoFamiliar.codTipVia = Scod_via
            'Frm_MantenimientoFamiliar.TxtDescTipVia = Sdes_via
            Frm_MantenimientoFamiliar.nombreVia = Snombre_domicilio
            Frm_MantenimientoFamiliar.numeroVia = Snumero_domicilio
            Frm_MantenimientoFamiliar.numeroInterior = Sinterior_domicilio
            Frm_MantenimientoFamiliar.tipoZona = Scod_zona
            Frm_MantenimientoFamiliar.nombreZona = Snom_zona_domicilio
            Frm_MantenimientoFamiliar.referencia = Sreferencia_domicilio
            Frm_MantenimientoFamiliar.codUbigeoDomicilio = Scod_ubigeo1
            
            Frm_MantenimientoFamiliar.TxtCodTipVia = Trim(GridEX1.Value(GridEX1.Columns("Cod_Via_Domicilio").Index))
            Frm_MantenimientoFamiliar.txtVia = Trim(GridEX1.Value(GridEX1.Columns("Nombre_Domicilio").Index))
            Frm_MantenimientoFamiliar.txtNumVia = Trim(GridEX1.Value(GridEX1.Columns("Numero_Domicilio").Index))
            Frm_MantenimientoFamiliar.TxtInt = Trim(GridEX1.Value(GridEX1.Columns("Interior_Domicilio").Index))
            Frm_MantenimientoFamiliar.txtCodZona = Trim(GridEX1.Value(GridEX1.Columns("Cod_Zona_Domicilio").Index))
            Frm_MantenimientoFamiliar.txtnomzona = Trim(GridEX1.Value(GridEX1.Columns("Nom_Zona_Domicilio").Index))
            Frm_MantenimientoFamiliar.txtrefe = Trim(GridEX1.Value(GridEX1.Columns("Referencia_Domicilio").Index))
            Frm_MantenimientoFamiliar.txtubiDomicilio = Trim(GridEX1.Value(GridEX1.Columns("Cod_Ubigeo_Domicilio").Index))
            
            
        End If
        
        Frm_MantenimientoFamiliar.txtCodubiMunicipalidad = Trim(GridEX1.Value(GridEX1.Columns("Cod_Ubigeo_Municipalidad_Partida_Nac").Index))
        Frm_MantenimientoFamiliar.txtcodnacionalidad = Trim(GridEX1.Value(GridEX1.Columns("Cod_Pais").Index))
                




        Frm_MantenimientoFamiliar.Txt_Destipo = Trim(GridEX1.Value(GridEX1.Columns("desparen").Index))
        Frm_MantenimientoFamiliar.txttipo2 = Trim(GridEX1.Value(GridEX1.Columns("rtpsparen").Index))
        Frm_MantenimientoFamiliar.TxtdescTipoDoc = Trim(GridEX1.Value(GridEX1.Columns("desdoc").Index))
        Frm_MantenimientoFamiliar.txtdoc2 = Trim(GridEX1.Value(GridEX1.Columns("codrtpsdoc").Index))
        
        If IsNull(GridEX1.Value(GridEX1.Columns("desubi").Index)) Then
        Frm_MantenimientoFamiliar.txtdesubimuni = Trim(" ")
        Else
        Frm_MantenimientoFamiliar.txtdesubimuni = Trim(GridEX1.Value(GridEX1.Columns("desubi").Index))
        End If
        
'        Frm_MantenimientoFamiliar.txtdesubimuni = GridEX1.Value(GridEX1.Columns("desubi").Index)
        Frm_MantenimientoFamiliar.txtDescNacionalidad = Trim(GridEX1.Value(GridEX1.Columns("despais").Index))
        Frm_MantenimientoFamiliar.txtnac2 = Trim(GridEX1.Value(GridEX1.Columns("rtpspais").Index))
        Frm_MantenimientoFamiliar.TxtDescTipVia = Trim(GridEX1.Value(GridEX1.Columns("desvia").Index))
        Frm_MantenimientoFamiliar.txtdesubidomicilio = Trim(GridEX1.Value(GridEX1.Columns("desdomi").Index))
        
        Frm_MantenimientoFamiliar.txtCodTipDocVinFam = Trim(GridEX1.Value(GridEX1.Columns("CodDocVinculoFamiliar").Index))
        Frm_MantenimientoFamiliar.txtDesTipDocVinFam = Trim(GridEX1.Value(GridEX1.Columns("DocVinculoFamiliar").Index))
        Frm_MantenimientoFamiliar.txtNumDocVincFam = Trim(GridEX1.Value(GridEX1.Columns("NumDocVinculoFamiliar").Index))
        
        If IsNull(GridEX1.Value(GridEX1.Columns("Des_Motivo_Baja").Index)) Then
        Frm_MantenimientoFamiliar.txtdescbaja = Trim(" ")
        Else
        Frm_MantenimientoFamiliar.txtdescbaja = Trim(GridEX1.Value(GridEX1.Columns("Des_Motivo_Baja").Index))
        End If
        
        If GridEX1.Value(GridEX1.Columns("flg_vive").Index) = "S" Then
            Frm_MantenimientoFamiliar.chkVive.Value = 1
            
        Else
            Frm_MantenimientoFamiliar.chkVive.Value = 0
        End If
        
        Frm_MantenimientoFamiliar.Show 1
         Set Frm_MantenimientoFamiliar = Nothing

        FAMILIARES
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        ELIMINAR
        FAMILIARES
    Case "IMPRIMIR"
        If GridEX1.RowCount = 0 Then Exit Sub
        'ImprimirFamiliares
        ImprimirFamiliaresExcel
        
    Case "SALIR"
        Unload Me
End Select
End Sub


Public Sub FAMILIARES()

strSQL = "Rh_Muestra_Datos_Familiares2  '" & scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
GridEX1.Columns("Cod_Fabrica").Width = 0
GridEX1.Columns("Cod_Tipo").Width = 0
GridEX1.Columns("Parentesco").Width = 800
GridEX1.Columns("Codigo").Width = 800
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Sec").Width = 400
GridEX1.Columns("Apellido_Nombres").Width = 2700
GridEX1.Columns("Dependiente").Width = 950
GridEX1.Columns("Trabaja_Empresa").Width = 1200

GridEX1.Columns("Cod_TipoDocIde").Width = 800
GridEX1.Columns("Nro_DocIde").Caption = "Codigo"
GridEX1.Columns("Apellido_Paterno").Width = 400
GridEX1.Columns("Apellido_Materno").Width = 2700
GridEX1.Columns("Nombre_Trabajador").Width = 950
GridEX1.Columns("Sexo").Width = 1200
GridEX1.Columns("Tipo_Docum_Asociado").Width = 800
GridEX1.Columns("Num_Carta_Atencion_Medica").Caption = "Codigo"
GridEX1.Columns("Flg_Status_Activo").Width = 400
GridEX1.Columns("Cod_Motivo_Baja").Width = 2700
GridEX1.Columns("Fec_Baja").Width = 950
GridEX1.Columns("Num_Resolucion_Directoral").Width = 1200
GridEX1.Columns("Flg_Domicilia_con_Trabajador").Width = 800
GridEX1.Columns("Cod_Ubigeo_Municipalidad_Partida_Nac").Caption = "Codigo"
GridEX1.Columns("Cod_Pais").Width = 400
GridEX1.Columns("Cod_Via_Domicilio").Width = 2700
GridEX1.Columns("Nombre_Domicilio").Width = 950
GridEX1.Columns("Numero_Domicilio").Width = 1200
GridEX1.Columns("Interior_Domicilio").Width = 800
GridEX1.Columns("Cod_Zona_Domicilio").Caption = "Codigo"
GridEX1.Columns("Nom_Zona_Domicilio").Width = 400
GridEX1.Columns("Referencia_Domicilio").Width = 2700
GridEX1.Columns("Cod_Ubigeo_Domicilio").Width = 950

GridEX1.Columns("desdoc").Width = 0
GridEX1.Columns("codrtpsdoc").Width = 0
GridEX1.Columns("desubi").Width = 0
GridEX1.Columns("despais").Width = 0
GridEX1.Columns("rtpspais").Width = 0
GridEX1.Columns("desvia").Width = 0
GridEX1.Columns("desparen").Width = 0
GridEX1.Columns("rtpsparen").Width = 0
GridEX1.Columns("desdomi").Width = 0
GridEX1.Columns("Des_Motivo_Baja").Width = 0
GridEX1.Columns("PartidaMatrimonio").Width = 0
'GridEX1.Columns("Desc_DocPater").Width = 0
'GridEX1.Columns("Apellido_Nombres").Width = 3000

End Sub



Private Sub ELIMINAR()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar Datos Familiares"
    
    If MsgBox("Desea Eliminar Datos Familiares", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
     SQL = "Rh_Actualiza_Datos_Familiares 'D','" & scod_fabrica & "','" & stip_trabajador & "','" & scod_trabajador & _
    "','" & GridEX1.Value(GridEX1.Columns("cod_Tipo").Index) & "','" & GridEX1.Value(GridEX1.Columns("Sec").Index) & "','','','','','','" & vusu & "','" & ComputerName & "','','',''"

    ExecuteSQL cCONNECT, SQL
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub

Sub ImprimirFamiliaresExcel()

Dim strCadena As String, rs As New ADODB.Recordset, strSQL As String, sTitulo1 As String
Dim trabajador  As String
On Error GoTo ErrorHandler

  strSQL = "Rh_Muestra_Datos_Familiares_Impresion '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "'"
  
  Set rs = GetRecordset(cCONNECT, strSQL)
  
  trabajador = Trim(DevuelveCampo(" SELECT  Apellido_Paterno +' '+ Apellido_Materno +'  '+ Nombre_Trabajador   FROM TG_OPERARIO WHERE TIP_TRABAJADOR= '" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "' AND COD_TRABAJADOR='" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "' ", cCONNECT))
  
  
  If rs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
  End If
    
    Dim oo As Object
    Dim sRutaLogo As String
    
    vRuta = "C:\Program Files\Gestion de Pedidos"

    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    oo.Workbooks.Open vRuta & "\rpt_DatosFamiliares.XLT"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", sRutaLogo, rs, trabajador, trabajador
    
    Set oo = Nothing
    
    Exit Sub
ErrorHandler:
        MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
  
  
End Sub


Sub ImprimirFamiliares()
Dim strCadena As String, rs As New ADODB.Recordset, strSQL As String
Dim oPrint As LibraryVB.clsPrintFile
Dim mRs As ADODB.Recordset
Dim iLinDet  As Integer
On Error GoTo ErrorHandler
Dim x As Integer
Dim Z As Double
Dim cLineas As Integer

Z = 0
Set oPrint = New clsPrintFile

Open "c:\FichaFamiliares.txt" For Output As #1

  strSQL = "Rh_Muestra_Datos_Familiares_Impresion '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "'"


  Set rs = GetRecordset(cCONNECT, strSQL)



  Plin Chr(15) & "   "
  Lineas 1
  strCadena = "   " & "*Empresa : " & DevuelveCampo("select Nom_Fabrica from tg_empresa where cod_fabrica='" & Me.scod_fabrica & "'", cCONNECT) & "                       *Fecha : " & Date
  Plin strCadena
  
  Plin "   " & "________________________________________________________________________________________"
    
  strCadena = "   " & "*Codigo : " & stip_trabajador & scod_trabajador
  Plin strCadena

  strCadena = "   " & "*Trabajador : " & Sdestrabajador
  Plin strCadena
  
  rs.MoveFirst
  ilin = 0
  cLineas = 52
  
  For i = 1 To rs.RecordCount
  With rs
  Plin Chr(15) & "   "
  'Lineas 1
  strCadena = "   " & "*Parentesco : " & rs!Parentesco
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
  Plin strCadena
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
  Plin "   " & "________________________________________________________________________________________"
    

  strCadena = "   " & "*Apellidos y Nombres : " & rs!Apellido_Nombres1
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
  Plin strCadena
  
  If rs!Flg_Status_Activo = "A" Then
    strCadena = "   " & "*Estado : " & "ACTIVO"
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
  Else
    strCadena = "   " & "*Estado : " & "INACTIVO"
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Motivo de Baja : " & rs!des_motivo_baja
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
  End If
  
  
  
  strCadena = "   " & "*Num_Carta_Atencion_Medica : " & rs!Num_Carta_Atencion_Medica
  If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
  End If
  Plin strCadena
  strCadena = "   " & "*Tipo de Documento : " & rs!TipodDocumento
  If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
  End If
  Plin strCadena
  strCadena = "   " & "*Nro de Documento : " & rs!nro_docide
  If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
  End If
  Plin strCadena
  strCadena = "   " & "*Fecha de Nacimiento : " & rs!Fec_Nacimiento
  If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
  End If
  Plin strCadena
  strCadena = "   " & "*Sexo : " & rs!Sexo
  If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
  End If
  Plin strCadena
  strCadena = "   " & "*Fecha Ingreso : " & rs!fecha_ingreso
  If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
  End If
  Plin strCadena
  strCadena = "   " & "*Fecha Baja : " & rs!Fec_Baja
  If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
  End If
  Plin strCadena
  
  If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
  End If
  
  Plin "   " & "------------------------------------------------------------------------------------------------------"
  
    strCadena = "   " & "*Num.Resolucion Directoral : " & rs!Num_Resolucion_Directoral
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Domicilia Con Trabajador : " & rs!Flg_Domicilia_con_Trabajador
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Vive: " & rs!Flg_Vive
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Ubigeo Dist. Part.Nac: " & rs!UbigeoPN
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Pais de Nacionalidad: " & rs!Pais
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Tipo de Via: " & rs!des_via
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Nombre de Domicilio: " & rs!Nombre_domicilio
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Numero de Domicilio: " & rs!Numero_Domicilio
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Interior de Domicilio: " & rs!Interior_Domicilio
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    Plin strCadena
    strCadena = "   " & "*Descripcion de Zona: " & rs!Des_Zona
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    
    Plin strCadena
    strCadena = "   " & "*Nombre de Zona de Domicilio: " & rs!Nom_Zona_Domicilio
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    
    Plin strCadena
    strCadena = "   " & "*Referencia de Domicilio: " & rs!Referencia_Domicilio
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    
    Plin strCadena
    strCadena = "   " & "*Ubigeo de Domicilio: " & rs!UbigeoDo
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    
    Plin strCadena
    strCadena = "   " & "*Grado de Instruccion: " & rs!Grado_Instruccion
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    
    Plin strCadena
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    
    Plin "   " & "------------------------------------------------------------------------------------------------------"
    
    strCadena = "   " & "*Trabaja en Empresa: " & rs!Trabaja_Empresa & "  " & "*Dependiente: " & rs!Dependiente & "  " & "*Autorizado por Gerencia: " & rs!Flg_Autorizar & "  " & "*:Autorizado PDT " & rs!Flg_Pdt
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    
    Plin strCadena
    If ilin = cLineas Then
      Plin Chr(12)
      ilin = 0
      cLineas = 57
    End If
    
    Plin "   " & "________________________________________________________________________________________"
 End With
  

  
 rs.MoveNext

 Next


  Close #1
  
'oPrint.SendPrint "c:\workarea\FichaTrabajador.txt"
oPrint.SendPrint "c:\FichaFamiliares.txt"
Set oPrint = Nothing

'Unload Me
Exit Sub
Resume
ErrorHandler:
    Close #1
    ErrorHandler Err, "Impresion Factura"
End Sub

Sub Lineas(Cantidad As Integer)
Dim i As Integer
For i = 0 To Cantidad
  Plin "     "
Next i
End Sub


