VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mConnect As String

Private Declare Function PutFocus Lib "user32" _
   Alias "SetFocus" _
  (ByVal hwnd As Long) As Long


Public Property Get Parent() As Object
    Set Parent = oMDIParent
End Property
Public Property Let Parent(ByVal vnewvalue As Object)
    Set oMDIParent = vnewvalue
End Property
Public Property Get Language() As Integer
    Language = iLanguage
End Property
Public Property Let Language(ByVal vnewvalue As Integer)
    iLanguage = vnewvalue
End Property
Public Property Let Rutas(ByVal mRutas As Variant)
    vRuta = mRutas
End Property
Public Property Get Rutas()
    Rutas = vRuta
End Property
Public Property Let Cod_Empresa(ByVal mCod_Empresa As String)
    vemp = mCod_Empresa
    bCargaConexion = True
End Property
Public Property Let Cod_Perfil(ByVal mCod_Perfil As String)
    vper = mCod_Perfil
End Property
Public Property Let Cod_Opcion(ByVal mCod_Opcion As String)
    'gsCod_Opcion = mCod_Opcion
End Property
Public Property Let Key_Node(ByVal mKey_Node As String)
    'gsKey_Node = mKey_Node
End Property
Public Property Let Permisos(ByVal mPermisos As String)
    'gsPermisos = mPermisos
End Property
Public Property Let Nom_Empresa(ByVal vnewvalue As String)
    'gsNomEmpresa = vnewvalue
End Property
Public Property Let Nom_Aplicacion(ByVal vnewvalue As String)
    'gsNomAplicacion = vnewvalue
End Property
Public Property Let Nom_Opcion(ByVal vnewvalue As String)
    vNomFor = vnewvalue
End Property
Public Property Let UserName(ByVal vnewvalue As String)
    vusu = vnewvalue
End Property
Public Property Get UserName() As String
    UserName = vusu
End Property
Public Property Let ConnectEmpresa(ByVal vnewvalue As String)
    mConnect = vnewvalue
    cCONNECT = mConnect
End Property
Public Property Let ConnectSeguridad(ByVal vnewvalue As String)
    cSEGURIDAD = vnewvalue
End Property

Public Function GetForm(sFormName) As Object

sFormName = Trim(UCase(sFormName))
Select Case sFormName
    Case "FRM_RPTCOSTOS"
        Set GetForm = New Frm_RptCostos
    Case "FRM_RPTCOSTOSLIQ"
        Set GetForm = New frm_RptCostosLiq
    Case "FRMMANTECONCEPTOS"
        Set GetForm = New FrmManteConceptos
    Case "FRM_SHOW_PLANVACACIONES"
        Set GetForm = New Frm_Show_PlanVacaciones
    Case "FRM_SHOWVACACIONES"
        Set GetForm = New Frm_ShowVacaciones
    Case "FRM_VACCANCELACIONES"
        Set GetForm = New Frm_VacCancelaciones
    Case "FRM_SHOW_PLANILLA_RESUMIDA"
        Set GetForm = New frm_show_planilla_Resumida
        
    Case "FRM_DATOSTRABAJADOR"
        Set GetForm = New Frm_DatosTrabajador

    Case "FRM_SHOW_CTTAPERSONAL"
        Set GetForm = New Frm_Show_cttaPersonal
    Case "FRM_SHOW_GENERARPLANILLA"
        Set GetForm = New frm_Show_GenerarPlanilla
    Case "FRM_COMPROBANTE_RETENCIONES"
        Set GetForm = New Frm_Comprobante_Retenciones
    Case "FRM_SHOW_CONCEPTOS_FIJOS"
        Set GetForm = New Frm_Show_Conceptos_Fijos
    Case "FRMMANTE_AFP"
        Set GetForm = New FrmMante_Afp
    Case "FRM_SHOW_REGISTROHORAS"
        Set GetForm = New Frm_Show_RegistroHoras
    Case "FRM_UTILIDADES_COTTON"
        Set GetForm = New Frm_Utilidades_Cotton
    Case "FRMRPTPROMEDIOHORASTRAB"
        Set GetForm = New FrmRptPromedioHorasTrab
    Case "FRM_DETALLE_SEMANAL"
        Set GetForm = New Frm_Detalle_Semanal
    Case "FRM_BASE_IMPONIBLE_IMPUESTOS"
        Set GetForm = New Frm_Base_Imponible_Impuestos
    Case "FRMCTS"
        Set GetForm = New FrmCTS
    Case "FRMIMPCABECPLANILLAOFICIAL"
        Set GetForm = New frmImpCabecPlanillaOficial
    Case "FRM_SHOWQUINTA"
        Set GetForm = New Frm_ShowQuinta
    Case "FRM_SUELDOS_BASICOS"
        Set GetForm = New Frm_Sueldos_Basicos
    Case "FRM_COMPARATIVO"
        Set GetForm = New Frm_Comparativo
    Case "FRMMUESTRATRABAJADORESCESADOS"
        Set GetForm = New FrmMuestraTrabajadoresCesados
    Case "FRM_SOBRETIEMPOMAYORES"
        Set GetForm = New Frm_SobretiempoMayores
    Case "FRMCALCULOCTS"
        Set GetForm = New frmCalculoCTS
    Case "FRM_REGULARIZACION_MARCACIONES_COTTON_BELL"
        Set GetForm = New frm_Regularizacion_Marcaciones_Cotton_Bell
    Case "FRM_MANTENIMIENTOSUBSIDIOS"
        Set GetForm = New Frm_MantenimientoSubsidios
    Case "FRM_SHOW_GENERARUTILIDADES"
        Set GetForm = New frm_Show_GenerarUtilidades
    Case "FRM_MANTEPRESTADORESSERVICIOS"
        Set GetForm = New frm_MantePrestadoresServicios
    Case "FRMCASILLEROSPORFABRICA"
        Set GetForm = New frmCasillerosPorFabrica
    Case "FRMMANTENIMIENTOUNIDAD_REFERENCIAL"
        Set GetForm = New frmMantenimientoUnidad_Referencial
    Case "FRMAJUSTEMENSUALOBREROSCOTTON"
        Set GetForm = New frmAjusteMensualObrerosCotton
    Case "FRMPRUEBAVR"
        Set GetForm = New frmPruebaVR
    Case "FRMMANTENIMIENTOREMUNERACIONESAFECTOCONCEPTOS"
        Set GetForm = New frmMantenimientoRemuneracionesAfectoConceptos
    Case "FRM_ADICIONA_FERIADOS"
        Set GetForm = New Frm_Adiciona_Feriados
    Case "FRM_GENERARARCHIVORTPS"
        Set GetForm = New Frm_GenerarArchivoRTPS
    Case "FRMCONCEPTOSPLANILLAXRANGOPERIODO"
        Set GetForm = New frmConceptosPlanillaxRangoPeriodo
    Case "FRMRHFERIADOS"
        Set GetForm = New frmRhFeriados
    Case "FRM_RPTVACACIONES"
      Set GetForm = New frm_RptVacaciones
     Case "FRM_RTPSCONSISTENCIAS"
      Set GetForm = New frm_RTPSConsistencias
     Case "FRMMANTENIMIENTOASCONCEPTOS"
      Set GetForm = New FrmMantenimientoASConceptos
    Case "FRM_RPTPRESTAMOS"
      Set GetForm = New Frm_RptPrestamos
    Case "FRMMARCACIONESSINPROCESO"
      Set GetForm = New frmMarcacionesSinProceso
    Case "FRMTRANSVENTASTIENDA"
      Set GetForm = New FrmTransVentasTienda
    Case "FRM_RPTADELANTOSUELDOSALARIO"
      Set GetForm = New Frm_RptAdelantoSueldoSalario
    Case "FRM_RPTPROMEDIOSEMESTRALTRABAJADORES"
        Set GetForm = New Frm_RptPromedioSemestralTrabajadores
'    Case "FRMRH_MANSOBRETIEMPOCENCOS"
'        Set GetForm = New frmRH_ManSobreTiempoCenCos
    Case "FRMRPTPROVISIONESCONTABLES"
        Set GetForm = New frmRptProvisionesContables
    Case "FRMMANCENTRO_COSTO"
        Set GetForm = New FrmManCentro_Costo
    Case "FRM_FOTOCHECK"
        Set GetForm = New Frm_fotocheck
    Case "FRMPROVISIONVACACIONES"
        Set GetForm = New frmProvisionVacaciones
    Case "FRM_ANAVACTRAB"
        Set GetForm = New Frm_AnaVacTrab
    Case "FRM_RPTCOSTOSESPEC"
        Set GetForm = New Frm_RptCostosEspec
    Case "FRMPAGO_PLANILLAS"
        Set GetForm = New FrmPago_Planillas
    Case "FRM_SHOWPLANILLATOLERANCIA"
   
        Set GetForm = New frm_showPlanillaTolerancia
    Case "FRMNIVELASUELDOSBASICOS"
        Set GetForm = New frmNivelaSueldosbasicos
    Case "FRMSUELDOSBASICOSTRABAJADORES"
        Set GetForm = New frmSueldosBasicosTrabajadores
    Case "FRM_MANTETRABAJADORES"
        Set GetForm = New Frm_ManteTrabajadores
    Case "FRMMUESTRAFOTO"
        Set GetForm = New frmMuestraFoto
    Case "FRMCONSULTATRABAJADOR"
        Set GetForm = New frmConsultaTrabajador
    Case "FRMNUEVOTRABAJADORHONORARIO"
        Set GetForm = New frmNuevoTrabajadorHonorario
    Case "FRM_SHOW_LINEACREDPERSONAL"
        Set GetForm = New Frm_Show_LineaCredPersonal
    Case "FRMMADREGESTANTE"
        Set GetForm = New FrmMadreGestante
    Case "FRM_REPORTE_VARIACION_EMPLEO_ANUAL"
        Set GetForm = New Frm_Reporte_Variacion_Empleo_Anual
        
    Case "FRM_MANTENIMIENTO_AMONESTACIONES"
        Set GetForm = New Frm_Mantenimiento_Amonestaciones
        
    Case "FRM_GENERARARCHIVORTPS_TREG"
        Set GetForm = New Frm_GenerarArchivoRTPS_TREG
        
    Case "FRM_AMONESTACIONES_SUSPENCIONES"
        Set GetForm = New Frm_Amonestaciones_Suspenciones
    
    Case "FRM_PROVICIONES_TRABAJADORES"
       Set GetForm = New Frm_Proviciones_Trabajadores

    Case "FRMRPTRESUMENINGRESOSPORAREA"
       Set GetForm = New FrmRptResumenIngresosPorArea
       
    Case "FRM_MANTENIMIENTO_PERMISOS"
       Set GetForm = New Frm_Mantenimiento_Permisos
       
    Case "FRM_LECTURA_PERMISOS"
       Set GetForm = New Frm_Lectura_Permisos
       
    Case "FRMRPTRESUMENINGRESOSPORPERIODO"
       Set GetForm = New FrmRptResumenIngresosPorPeriodo
       
    Case "FRMRPTMUESTRAHORASEXTRASAREA"
       Set GetForm = New frmRptMuestraHorasExtrasArea
       
    Case "FRM_SHOW_PLANILLA_RESUMIDA_MANTEN"
       Set GetForm = New frm_show_planilla_Resumida_Manten
  
    Case "FRM_SHOW_GENERARPLANILLABONO"
       Set GetForm = New frm_Show_GenerarPlanillaBono
       
    Case "FRMCALCULOSUBSIDIO"
       Set GetForm = New FrmCalculoSubsidio
       
    Case "FRM_PLANILLA_DETALLADA_POR_SEMANA"
       Set GetForm = New Frm_Planilla_Detallada_Por_Semana
       
    Case "FRM_REPORTE_MARCACIONES"
        Set GetForm = New Frm_Reporte_Marcaciones
        
    Case "FRM_RPTINDICEAUSENTISMOPERSONAL"
        Set GetForm = New Frm_RptIndiceAusentismoPersonal
        
    Case "FRM_RPTINASISTENCIA_TARDANZA"
        Set GetForm = New Frm_RptInasistencia_Tardanza
        
    Case "FRM_PLANILLA_INGRESOS_POR_RANGO"
        Set GetForm = New Frm_Planilla_Ingresos_Por_Rango
        
    Case "FRM_SEGUIMIENTOLEGAJOS"
        Set GetForm = New Frm_SeguimientoLegajos
            
    Case "FRM_RPTSEGUIMIENTOLEGAJOS"
        Set GetForm = New Frm_RptSeguimientoLegajos
    
    Case "FRM_RESUMEN_INGRESOS_POR_RANGO"
        Set GetForm = New Frm_Resumen_Ingresos_Por_Rango
    
    Case "FRM_RPTINDICEVARIACIONEMPLEO"
        Set GetForm = New Frm_RptIndiceVariacionEmpleo
    
    Case "FRMIMPFOTOCHECK"
        Set GetForm = New FrmImpFotocheck
            
    Case "FRMRPTCAMBIOREGIMENPENSION"
        Set GetForm = New FrmRptCambioRegimenPension
        
    Case "FRM_PLANILLARESUMENGERENCIAL"
        Set GetForm = New Frm_PlanillaResumenGerencial
    
    Case "FRMCIERREASISTENCIA"
        Set GetForm = New FrmCierreAsistencia
    
    Case "FRM_MANTENIMIENTOPORCENTAJELBS"
        Set GetForm = New Frm_MantenimientoPorcentajeLBS
    
    Case "FRMRPTDESCUENTOSPLANILLA"
        Set GetForm = New frmRptDescuentosPlanilla
    
    Case "FRMRPTHORASEXTRASPLANILLA"
        Set GetForm = New frmRptHorasExtrasPlanilla
    
    Case "FRM_SHOW_GENERARPLANILLAEXTRA"
        Set GetForm = New frm_Show_GenerarPlanillaExtra
    
    Case "FRM_RPTBONOPORASISTENCIA"
        Set GetForm = New Frm_RptBonoPorAsistencia
    
    Case "FRM_RPTPROVISIONESCONTABLES"
        Set GetForm = New Frm_RptProvisionesContables
                
    Case "FRM_RPTRATIOVACACIONES"
        Set GetForm = New Frm_RptRatioVacaciones
    
    Case "FRMASIGNARTRABAJADORBONOS"
        Set GetForm = New FrmAsignarTrabajadorBonos
        
    Case "FRM_PROCESABONOSHUACHIPA"
        Set GetForm = New Frm_ProcesaBonosHuachipa
    
    Case "FRMTRABAJADORDESCUENTOCOMEDOR"
        Set GetForm = New FrmTrabajadorDescuentoComedor
    
    Case "FRM_MANTENIMIENTOTRABAJADORESEPS"
        Set GetForm = New Frm_MantenimientoTrabajadoresEPS
        
    Case "FRMREGISTRAREQUISITORIADO3"
        Set GetForm = New frmregistrarequisitoriado3
            
    Case "FRM_RPTBONOPORRECONOCIMIENTO"
        Set GetForm = New Frm_RptBonoPorReconocimiento
    
    Case "FRM_RPTBONOTEJEDURIA"
        Set GetForm = New Frm_RptBonoTejeduria
          
'    Case "FRM_AMONESTACIONES_SUSPENSIONES_DETALLE"
'    Set GetForm = New Frm_Amonestaciones_Suspensiones_Detalle
    
'Case "FRM_TOOLBAR"
'    Set GetForm = New Frm_Toolbar
End Select
End Function





Public Function OpenForm(ByVal strFormName As String, ByVal lngParentHwnd As Long) As Long

    Dim objForm As Form
'    Dim objForm2 As Form
    On Error GoTo eH

    'We don't want to allow creating multiple instances of the same form
    'so we return the existing form handle if it is in the Forms collection

    'Set objForm = GetFormVB6(strFormName)
    Set objForm = GetForm(strFormName)
    
'    Set objForm2 = GetForm("FRM_TOOLBAR")
'
'    Dim iTemp As Integer
'    iTemp = 1
'    objForm2.CambiarContenedor iTemp, objForm
    
    
    

    If objForm Is Nothing Then
                
        'Creates a new instance of the form
        Set objForm = VB.Forms.Add(strFormName)
        OpenForm = objForm.hwnd
    
    Else
    
        'If it is already open then return the handle
        OpenForm = objForm.hwnd
    
    End If
    
    Exit Function
    
eH:

    err.Clear
    OpenForm = 0 'Return Error
    
End Function

Public Function GetWindowBorderStyle(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowBorderStyle = -1
    Else
        GetWindowBorderStyle = objForm.BorderStyle
    End If

End Function

Public Sub SetWindowBorderStyle(ByVal lngHandle As Long, ByVal lngBorderStyle As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If Not objForm Is Nothing Then
        ChangeFormBorder objForm, lngBorderStyle
    End If
 
End Sub

Public Function GetWindowTitle(ByVal lngHandle As Long) As String

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowTitle = ""
    Else
        GetWindowTitle = objForm.Caption
    End If

End Function

Public Function GetWindowWidth(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowWidth = 0
    Else
        GetWindowWidth = objForm.ScaleX(objForm.ScaleWidth, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowHeight(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowHeight = 0
    Else
        GetWindowHeight = objForm.ScaleX(objForm.ScaleHeight, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowState(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowState = 0
    Else
        GetWindowState = objForm.WindowState
    End If
    
End Function

Public Function GetStartUpPosition(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetStartUpPosition = 0
    Else
        GetStartUpPosition = objForm.StartUpPosition
    End If

End Function

Public Function ResizeForm(ByVal lngHandle As Long, ByVal lngAncho As Long, ByVal lngAlto As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then Exit Function

    On Error Resume Next
    
    objForm.Move 0, 0, objForm.ScaleX(lngAncho, vbPixels, vbTwips), objForm.ScaleY(lngAlto, vbPixels, vbTwips)

End Function

Public Function IsFormOpen(ByVal lngHandle As Long) As Boolean

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then
        IsFormOpen = False
    Else
        IsFormOpen = True
    End If

End Function

Public Function OpenFormCount() As Long

    OpenFormCount = VB.Forms.Count

End Function

Public Sub CloseForm(ByVal lngHandle As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then Exit Sub
    
    Dim oForm As Form
    Set oForm = GetFormVB6("Frm_Toolbar")
    
    If Not oForm Is Nothing Then
        Unload oForm
    End If
    
    Unload objForm

End Sub

Public Function GetMessage(ByVal lngHandle As Long, ByRef strParameters As String) As String

    strParameters = gstrParameters
    GetMessage = gstrMessage

End Function

Public Sub DeleteMessage()

    gstrMessage = ""
    gstrParameters = ""

End Sub


'------------------------------------------------------------------------------
' Métodos privados
'------------------------------------------------------------------------------

Private Function GetFormVB6(ByVal strFormName As String) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.Name = strFormName Then
            Set GetFormVB6 = objForm
            Exit Function
        End If
    Next
    
    Set GetFormVB6 = Nothing

End Function

Private Function GetFormByHandle(ByVal lngHandle As Long) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.hwnd = lngHandle Then
            Set GetFormByHandle = objForm
            Exit Function
        End If
    Next
    
    Set GetFormByHandle = Nothing

End Function

'Public Function Showform(ByVal sform As String)
'    Main2 GetForm(sform)
'End Function

Public Sub PrintPreview(ByVal strFormName As String)
    Dim Frm As Form
    Dim oGrx As GridEx
    Dim oControl As Control
    
    Set Frm = GetFormVB6(strFormName)
    
    For Each oControl In Frm.Controls
        If TypeOf oControl Is GridEX20.GridEx Then
            With oControl.PrinterProperties
                .RepeatHeaders = True
                .TranslateColors = True
                '.FooterString(jgexHFLeft) = Now
                'Right footer is set in the BeforePrintPage to indicate page number
            End With
            Load frmPreview
            frmPreview.Move Frm.Left, Frm.Top, Frm.Width, Frm.Height
            oControl.PrintPreview frmPreview.grPrev, False
            frmPreview.Show 1
            Set frmPreview = Nothing
            Exit For
        End If
    Next
    
End Sub


Public Sub GetControlFocus(ByVal lngHandle As Long)
On Error GoTo errx
    Dim Success As Long
    Dim SavedWnd As Long
    Dim moveLines As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

         
    'save the window handle of the control that currently has focus
    'If Not objForm.ActiveControl Is Nothing Then
       SavedWnd = objForm.ActiveControl.hwnd
    'End If
       
    'Restore the focus to the original control
    Call PutFocus(lngHandle)
    'If Not objForm.ActiveControl Is Nothing Then
        Call PutFocus(SavedWnd)
    'End If
errx:
    'err.Raise 12555, "Configuración", "Configurando Ventana"
    MsgBox "Configurando Ventana", vbInformation, "Configuración"
    'MsgBox ""
End Sub


Public Property Get AnoPeriodoContableVigente() As String
    AnoPeriodoContableVigente = sAnoPeriodoContableVigente
End Property

Public Property Let AnoPeriodoContableVigente(ByVal vnewvalue As String)
    sAnoPeriodoContableVigente = vnewvalue
    sAnoContableVigente = Mid(sAnoPeriodoContableVigente, 1, 4)
    sPeriodoContableVigente = Mid(sAnoPeriodoContableVigente, 5, 2)
End Property


