VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmMantenimientoRemuneracionesAfectoConceptos 
   Caption         =   "Mantenimiento Remuneraciones Afectas Conceptos"
   ClientHeight    =   6624
   ClientLeft      =   60
   ClientTop       =   348
   ClientWidth     =   9276
   LinkTopic       =   "Form1"
   ScaleHeight     =   6624
   ScaleWidth      =   9276
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   9135
      Begin VB.TextBox txtTip_Concepto 
         Height          =   285
         Left            =   5880
         TabIndex        =   6
         Top             =   960
         Width           =   375
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1920
         TabIndex        =   2
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2640
         TabIndex        =   3
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2640
         TabIndex        =   1
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1920
         MaxLength       =   3
         TabIndex        =   0
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox Txt_DesRemuneracionAfecto 
         Height          =   285
         Left            =   3000
         TabIndex        =   5
         Top             =   960
         Width           =   2895
      End
      Begin VB.TextBox Txt_CodRemuneracionAfecta 
         Height          =   285
         Left            =   1920
         MaxLength       =   5
         TabIndex        =   4
         Top             =   960
         Width           =   975
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   7680
         TabIndex        =   7
         Top             =   240
         Width           =   1365
         _ExtentX        =   2117
         _ExtentY        =   868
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
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   600
         Width           =   1125
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label2 
         Caption         =   "Remuneracion Afecta"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   960
         Width           =   1575
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4215
      Left            =   120
      TabIndex        =   12
      Top             =   1680
      Width           =   9135
      _ExtentX        =   16108
      _ExtentY        =   7430
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   288
      ColumnsCount    =   2
      Column(1)       =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":0352
      Column(2)       =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":04BE
      FormatStyle(2)  =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":05F6
      FormatStyle(3)  =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":06A6
      FormatStyle(4)  =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":075A
      FormatStyle(5)  =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":0832
      FormatStyle(6)  =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":08EA
      FormatStyle(7)  =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":09CA
      FormatStyle(8)  =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmMantenimientoRemuneracionesAfectoConceptos.frx":12CE
      PrinterProperties=   "frmMantenimientoRemuneracionesAfectoConceptos.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   120
      TabIndex        =   13
      Top             =   6000
      Width           =   3735
      _ExtentX        =   6583
      _ExtentY        =   910
      Custom          =   $"frmMantenimientoRemuneracionesAfectoConceptos.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5760
      Top             =   6000
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMantenimientoRemuneracionesAfectoConceptos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo As String
Public descripcion As String
Public TipoAdd As String

Dim strSQL As String




Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "BUSCAR"
    BUSCAR
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        Dim frmAdicRem As New frmAdiccionaRemuneracionAfectaConcepto
        frmAdicRem.cod_fabrica = Me.Txtcod_Fabrica
        frmAdicRem.Tip_Planilla = Me.Txt_Tipo
        frmAdicRem.Cod_RemAfecta = Me.Txt_CodRemuneracionAfecta
        frmAdicRem.Tip_Concepto = Me.txtTip_Concepto
        Set frmAdicRem.oParent = Me
        frmAdicRem.CargaGrilla
        frmAdicRem.Show 1
        Set frmAdicRem = Nothing
    Case "ELIMINAR"
        Eliminar_Datos
        BUSCAR
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub Txt_CodRemuneracionAfecta_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_CodRemuneracionAfecta.Text) = "" Then
            Call Me.BUSCA_REMUNERACIONAFECTA(3)
        Else
            Call Me.BUSCA_REMUNERACIONAFECTA(1)
        End If
        'If Txt_CodRemuneracionAfecta <> "" Then Txt_CodRemuneracionAfecta.SetFocus
    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        'If Txt_Tipo <> "" Then Txt_CodRemuneracionAfecta.SetFocus
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabrica 1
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
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
            Me.Txt_Tipo.SetFocus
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
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(descripcion)
                        Me.Txt_CodRemuneracionAfecta.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    If Sopcion = 1 Then FunctButt1.SetFocus
                    If Sopcion = 2 Then TxtTip_Trabajador.SetFocus
    End Select
    codigo = ""
    descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub
Public Sub BUSCA_REMUNERACIONAFECTA(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  RH_Remuneraciones_Afectas WHERE Cod_RemAfecta = '" & Trim(Me.Txt_CodRemuneracionAfecta.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_DesRemuneracionAfecto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    strSQL = "SELECT Tip_Concepto as 'TipConcepto' FROM  RH_Remuneraciones_Afectas WHERE Cod_RemAfecta = '" & Trim(Me.Txt_CodRemuneracionAfecta.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.txtTip_Concepto.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral3
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_RemAfecta as 'Código', Des_RemAfecta as 'Descripción',Tip_Concepto as 'TipoConcepto' FROM RH_Remuneraciones_Afectas WHERE Des_RemAfecta LIKE '%" & Trim(Me.Txt_DesRemuneracionAfecto.Text) & "%' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Cod_RemAfecta as 'Código', Des_RemAfecta AS 'Descripción',Tip_Concepto as 'TipoConcepto' FROM RH_Remuneraciones_Afectas  ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_CodRemuneracionAfecta = Trim(codigo)
                        Me.Txt_DesRemuneracionAfecto = Trim(descripcion)
                        Me.txtTip_Concepto = Trim(TipoAdd)
                        Me.FunctButt1.SetFocus
                    End If
                    Set oTipo = Nothing
                    
                    Set rs = Nothing
    End Select
    codigo = ""
    descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Public Sub BUSCAR()
On Error GoTo Err_Buscar
    
strSQL = "EXEC rh_Muestra_Remuneracion_Afectas_Detalle '" & _
        Me.Txtcod_Fabrica & "','" & _
        Me.Txt_Tipo & "','" & _
        Me.Txt_CodRemuneracionAfecta & "','" & _
        Me.txtTip_Concepto & "','" & _
        vusu & "'"
                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.FrozenColumns = 4
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Inventario Saldos"
End Sub


Sub Eliminar_Datos()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
        
    Screen.MousePointer = vbHourglass

        strSQL = "EXEC UP_rh_Remuneraciones_Afectas_Detalle '" & _
        "D" & "','" & _
        GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Tip_Planilla").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Cod_RemAfecta").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Tip_Concepto").Index) & "','" & _
        GridEX1.Value(GridEX1.Columns("Cod_Concepto").Index) & "',0,'" & _
        vusu & "'"


        ExecuteCommandSQL cCONNECT, strSQL

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub


