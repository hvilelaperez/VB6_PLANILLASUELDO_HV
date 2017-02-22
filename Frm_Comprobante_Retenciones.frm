VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Comprobante_Retenciones 
   Caption         =   "Comprobante De Retenciones Sistema de Pensiones"
   ClientHeight    =   8205
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12510
   LinkTopic       =   "Form1"
   ScaleHeight     =   8205
   ScaleWidth      =   12510
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   6885
      TabIndex        =   12
      Top             =   7650
      Width           =   5580
      _ExtentX        =   9843
      _ExtentY        =   900
      Custom          =   $"Frm_Comprobante_Retenciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   6255
      Left            =   0
      TabIndex        =   9
      Top             =   1320
      Width           =   12495
      Begin GridEX20.GridEX GridEX1 
         Height          =   6015
         Left            =   60
         TabIndex        =   10
         Top             =   120
         Width           =   12375
         _ExtentX        =   21828
         _ExtentY        =   10610
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Comprobante_Retenciones.frx":015C
         Column(2)       =   "Frm_Comprobante_Retenciones.frx":0224
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Comprobante_Retenciones.frx":02C8
         FormatStyle(2)  =   "Frm_Comprobante_Retenciones.frx":0400
         FormatStyle(3)  =   "Frm_Comprobante_Retenciones.frx":04B0
         FormatStyle(4)  =   "Frm_Comprobante_Retenciones.frx":0564
         FormatStyle(5)  =   "Frm_Comprobante_Retenciones.frx":063C
         FormatStyle(6)  =   "Frm_Comprobante_Retenciones.frx":06F4
         ImageCount      =   0
         PrinterProperties=   "Frm_Comprobante_Retenciones.frx":07D4
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12375
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1440
         TabIndex        =   4
         Top             =   960
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   58392579
         CurrentDate     =   38779
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   11040
         TabIndex        =   5
         Top             =   480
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
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1440
         TabIndex        =   2
         Top             =   600
         Width           =   495
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1920
         TabIndex        =   3
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2160
         TabIndex        =   6
         Top             =   255
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1440
         MaxLength       =   3
         TabIndex        =   0
         Top             =   255
         Width           =   705
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   960
         Width           =   285
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   600
         Width           =   1125
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   570
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   480
      Top             =   6360
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Comprobante_Retenciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Dim strSQL As String

 


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
mostrar
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    ReporteContinuo
Case "ESSALUD"
    'If GridEX1.RowCount = 0 Then Exit Sub
    ReporteEssalud
Case "ONP"
    'If GridEX1.RowCount = 0 Then Exit Sub
    ReporteONP
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim estado As String

    Set oo = CreateObject("excel.application")
   
    oo.Workbooks.Open App.Path & "\Rh_Comprobante.XLT"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index), GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index), GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index), Format(DTPicker1, "yyyy"), cCONNECT
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub ReporteEssalud()
On Error GoTo ErrorImpresion

 Dim sEmpresa As String
 Dim sRuc As String
 Dim sDireccion As String
 Dim sTelefono As String

Dim AUXRS As ADODB.Recordset
Set AUXRS = GetRecordset(cCONNECT, " rh_Muestra_Comprobante_Retenciones_AFP_ESSALUD '" & Trim(Format(DTPicker1, "yyyy")) & "','" & Trim(Txt_Tipo.Text) & "','" & Trim(Txtcod_Fabrica.Text) & "'")

Dim oo As Object
 
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\Rh_EssaludOficial.XLT"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", AUXRS, Trim(Format(DTPicker1, "yyyy"))
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub ReporteONP()
On Error GoTo ErrorImpresion

Dim AUXRS As ADODB.Recordset
Set AUXRS = GetRecordset(cCONNECT, " rh_Muestra_Comprobante_Retenciones_ONP '" & Trim(Format(DTPicker1, "yyyy")) & "','" & Trim(Txt_Tipo.Text) & "','" & Trim(Txtcod_Fabrica.Text) & "'")

Dim oo As Object
 
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RH_ONPOficial.XLT"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", AUXRS, Trim(Format(DTPicker1, "yyyy"))
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

 
strSQL = "rh_Muestra_Comprobante_Retenciones_AFP '" & Format(DTPicker1, "yyyy") & "','" & Txt_Tipo & "','" & Txtcod_Fabrica & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.SetFocus

GridEX1.Columns("Cod_Fabrica").Width = 0
      
GridEX1.Columns("Codigo").Width = 800
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Nombre").Width = 2500
GridEX1.Columns("Nombre").Caption = "Nombre"
GridEX1.Columns("Nombre").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Base_Imponible").Width = 1200
GridEX1.Columns("Base_Imponible").Caption = "Imponible Afp"
GridEX1.Columns("Base_Imponible").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Base_Imponible_snp").Width = 1200
GridEX1.Columns("Base_Imponible_snp").Caption = "Imponible Snp"
GridEX1.Columns("Base_Imponible_snp").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Afp").Width = 1000
GridEX1.Columns("Afp").Caption = "Afp"
GridEX1.Columns("Afp").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Seguro").Width = 1000
GridEX1.Columns("Seguro").Caption = "Seguro"
GridEX1.Columns("Seguro").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Comision").Width = 1000
GridEX1.Columns("Comision").Caption = "Comision"
GridEX1.Columns("Comision").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Snp").Width = 1000
GridEX1.Columns("Snp").Caption = "Seguro"
GridEX1.Columns("Snp").HeaderAlignment = jgexAlignCenter


    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        
    End If


End Sub


Public Sub BUSCA_TIPTRABAJADOR(tipo As Integer)
On Error GoTo hand
    Select Case tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    If tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    DTPicker1.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub


Private Sub ReporteContinuo()
Dim strCadena As String, rs As New ADODB.Recordset, strSQL As String
Dim oPrint As LibraryVB.clsPrintFile
Dim mRs As ADODB.Recordset
Dim iLinDet  As Integer
On Error GoTo ErrorHandler
Dim X As Integer
Dim Z As Double
Dim sEmpresa As String, sEmpresa1 As String
Dim sRuc As String

sEmpresa = DevuelveCampo("SELECT DES_COMP_EMP FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
sRuc = DevuelveCampo("SELECT NUM_RUC FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
sEmpresa1 = DevuelveCampo("SELECT RAZ_SOCIAL FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
Z = 0
'Set oPrint = New clsPrintFile

'Open "c:\workarea\Retenciones.txt" For Output As #1

  strSQL = "rh_Muestra_Comprobante_Retenciones_AFP '" & Format(DTPicker1, "yyyy") & "','" & Txt_Tipo & "','" & Txtcod_Fabrica & "'"


  Set rs = GetRecordset(cCONNECT, strSQL)

  With rs
  
  
  Set oPrint = New clsPrintFile
  'Close #1
  Open "c:\workarea\Retenciones.txt" For Output As #1
    
    
  For i = 1 To rs.RecordCount


  'Plin Chr(15) & "   "
  Lineas 4

  strCadena = "                        CERTIFICADO DE RETENCIONES EFECTUADAS"
  Plin strCadena
  
  strCadena = "                          A LOS SISTEMAS DE SEGURIDAD SOCIAL"
  Plin strCadena
  
  strCadena = "                                    LEY º 27605"
  Plin strCadena
  
  strCadena = "                                   EJERCICIO " & Year(DTPicker1.Value)
  Plin strCadena
  
  
  Lineas 1
    
  strCadena = "    " & sEmpresa & ", con RUC Nº " & sRuc & " certifica :"
  Plin strCadena
  
  Lineas 1
  
  strCadena = "   Que a el(la) Sr.(a)(ita) : " & rs!NombreP
  Plin strCadena
  strCadena = "identificado(a) con Documento Nacional de Identidad Nº " & DevuelveCampo("select Nro_DocIde from tg_operario where cod_fabrica='" & rs!COD_FABRICA & "' and Tip_trabajador='" & rs!Tip_Trabajador & "' and cod_trabajador='" & rs!Cod_trabajador & "'", cCONNECT) & ", se le ha retenido"
  Plin strCadena
  strCadena = "la suma de S/. " & Format(rs!Afp + rs!Seguro + rs!Comision + rs!snp + rs!EsSalud, "#,###.00") & " , por concepto de Aportes a los Sistemas de Seguridad"
  Plin strCadena
  strCadena = "Social siguientes :"
  Plin strCadena
  
  Lineas 1

  strCadena = "1. SISTEMA PRIVADO DE PENSIONES :"
  Plin strCadena

  strCadena = "   Administradora de Fondos de Pensiones, AFP : " & DevuelveCampo("select Descripcion from tg_operario o join Rh_Afp_Personal r on o.cod_afp=r.cod_afp where cod_fabrica='" & rs!COD_FABRICA & "' and Tip_trabajador='" & rs!Tip_Trabajador & "' and cod_trabajador='" & rs!Cod_trabajador & "'", cCONNECT)
  Plin strCadena

  Lineas 1
  If (rs!Afp + rs!Seguro + rs!Comision) > 0 Then
    strCadena = "   - Aportes Obligatorios                            S/." & Space(15 - Len(Format(rs!Afp + rs!Seguro + rs!Comision, "#,###.00"))) & Format(rs!Afp + rs!Seguro + rs!Comision, "#,###.00")
  Else
    strCadena = "   - Aportes Obligatorios                            S/."
  End If
  
  Plin strCadena
  strCadena = "   - Comisión Variable"
  Plin strCadena
  strCadena = "   - Seguro"
  Plin strCadena

  Lineas 1
  
  strCadena = "2. SISTEMA NACIONAL DE PENSIONES :"
  Plin strCadena
  Lineas 1
  If rs!snp > 0 Then
    strCadena = "   - Aportes 13%                                     S/." & Space(15 - Len(Format(rs!snp, "#,###.00"))) & Format(rs!snp, "#,###.00")
  Else
    strCadena = "   - Aportes 13%                                     S/."
  End If
  Plin strCadena
  
  Lineas 1
  
  strCadena = "3. APORTES AL SISTEMA NACIONAL DE SALUD - ESSALUD :"
  Plin strCadena
  Lineas 1
  If (rs!EsSalud) > 0 Then
    strCadena = "   - Aportes a EsSalud 9%                            S/." & Space(15 - Len(Format(rs!EsSalud, "#,###.00"))) & Format(rs!EsSalud, "#,###.00")
  Else
    strCadena = "   - Aportes a EsSalud 9%                            S/."
  End If
  Plin strCadena

  Lineas 3
  
  strCadena = "Observaciones: ...................................................."
  Plin strCadena

  Lineas 1
  
  strCadena = "      He recibido de " & sEmpresa1 & " mi certificado de"
  Plin strCadena
  strCadena = "Retenciones a los Sistemas de Seguridad Social, correspondiente al año " & Year(DTPicker1.Value)
  Plin strCadena
  
  Lineas 2
  
  strCadena = "              Por la Empresa                         Recibi Conforme"
  Plin strCadena
  
  Lineas 3

  strCadena = "            ____________________                    __________________"
  Plin strCadena
  Plin "                                                   " & rs!Nombre
  Plin "                                                   " & rs!Codigo
  If Month(Date) = 1 Then mes = "Enero"
  If Month(Date) = 2 Then mes = "Febrero"
  If Month(Date) = 3 Then mes = "Marzo"
  If Month(Date) = 4 Then mes = "Abril"
  If Month(Date) = 5 Then mes = "Mayo"
  If Month(Date) = 6 Then mes = "Junio"
  If Month(Date) = 7 Then mes = "Julio"
  If Month(Date) = 8 Then mes = "Agosto"
  If Month(Date) = 9 Then mes = "Setiembre"
  If Month(Date) = 10 Then mes = Octubre
  If Month(Date) = 11 Then mes = Noviembre
  If Month(Date) = 12 Then mes = Diciembre
  
  Lineas 1
  
  'strCadena = "   " & "Lima, " & Format(Day(Date), "00") & " de " & Mes & " del " & Year(Date)
  strCadena = "   " & "Lima, " & Format(Day(Date), "00") & " de " & "Enero" & " del " & Year(Date)
  Plin strCadena
    
  Plin Chr(12)
  
  rs.MoveNext
    

  Next
  
 End With
  
  
Close #1
EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\workarea\Retenciones.txt-//-c:\workarea\Retenciones1.txt-//-windows-1252-//-ibm850-//-")
               
oPrint.SendPrint "c:\workarea\Retenciones1.txt"
Set oPrint = Nothing
      
  
'Close #1
  
'oPrint.SendPrint "c:\workarea\Retenciones.txt"
'Set oPrint = Nothing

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

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
        Txt_Tipo.SetFocus
    End If
    
End If

End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!COD_FABRICA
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

