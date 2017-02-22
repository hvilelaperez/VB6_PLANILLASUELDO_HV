VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frm_RptVacaciones 
   Caption         =   "Reporte de Vacaciones"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6180
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   6180
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2535
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   6135
      Begin VB.OptionButton Option1 
         Caption         =   "Fecha Pago"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   1335
      End
      Begin VB.Frame Frame2 
         Caption         =   "Opciones de Empleados"
         Height          =   825
         Left            =   3600
         TabIndex        =   11
         Top             =   120
         Width           =   2085
         Begin VB.OptionButton opttodos 
            Caption         =   "Todos"
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   13
            Top             =   270
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.OptionButton opttodos 
            Caption         =   "Vigentes"
            Height          =   225
            Index           =   1
            Left            =   120
            TabIndex        =   12
            Top             =   540
            Width           =   1905
         End
      End
      Begin VB.OptionButton optpagadas 
         Caption         =   "Pagadas"
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optfisico 
         Caption         =   "Descanzo Físico"
         Height          =   375
         Left            =   1440
         TabIndex        =   9
         Top             =   120
         Width           =   1935
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1440
         MaxLength       =   3
         TabIndex        =   1
         Top             =   1095
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2160
         TabIndex        =   0
         Top             =   1095
         Width           =   3705
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   1920
         TabIndex        =   4
         Top             =   1440
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1440
         TabIndex        =   2
         Top             =   1440
         Width           =   495
      End
      Begin VB.Frame Fra_Ano 
         Height          =   735
         Left            =   120
         TabIndex        =   18
         Top             =   1680
         Width           =   5895
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   1440
            TabIndex        =   5
            Top             =   240
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "yyyy"
            Format          =   52428803
            CurrentDate     =   38779
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Año"
            Height          =   195
            Left            =   240
            TabIndex        =   19
            Top             =   240
            Width           =   285
         End
      End
      Begin VB.Frame Fra_Fechas 
         Height          =   735
         Left            =   120
         TabIndex        =   15
         Top             =   1680
         Width           =   5895
         Begin MSComCtl2.DTPicker DTPicker2 
            Height          =   350
            Left            =   1440
            TabIndex        =   16
            Top             =   240
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   609
            _Version        =   393216
            Format          =   52428801
            CurrentDate     =   40582
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Fecha"
            Height          =   195
            Left            =   240
            TabIndex        =   17
            Top             =   240
            Width           =   450
         End
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   1080
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trabajador"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   1440
         Width           =   1125
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   1320
      TabIndex        =   3
      Top             =   2640
      Width           =   2760
      _ExtentX        =   4868
      _ExtentY        =   900
      Custom          =   $"frm_RptVacaciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frm_RptVacaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Dim Sopcion As String
  
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
mostrar
End Sub

Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

 
strSQL = "rh_Muestra_Comprobante_Retenciones_AFP_Mensual '" & Format(DTPicker1, "yyyy") & "','" & Txt_Tipo & "','002'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.SetFocus




GridEX1.Columns("Cod_Fabrica").Width = 0
      
GridEX1.Columns("Codigo").Width = 800
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

 GridEX1.Columns("Apellidos").Width = 2000
 GridEX1.Columns("Apellidos").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Nombre").Width = 2000
GridEX1.Columns("Nombre").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("dni").Width = 0
GridEX1.Columns("Tip_Trabajador").Width = 0
GridEX1.Columns("cod_trabajador").Width = 0
  

GridEX1.Columns("ENE").Width = 700
GridEX1.Columns("ENE").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("ENE").Format = "0.00"
GridEX1.Columns("FEB").Width = 700
GridEX1.Columns("FEB").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("FEB").Format = "0.00"
GridEX1.Columns("MAR").Width = 700
GridEX1.Columns("MAR").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("MAR").Format = "0.00"
GridEX1.Columns("ABR").Width = 700
GridEX1.Columns("ABR").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("ABR").Format = "0.00"
GridEX1.Columns("MAY").Width = 700
GridEX1.Columns("MAY").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("MAY").Format = "0.00"
GridEX1.Columns("JUN").Width = 700
GridEX1.Columns("JUN").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("JUN").Format = "0.00"
GridEX1.Columns("JUL").Width = 700
GridEX1.Columns("JUL").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("JUL").Format = "0.00"
GridEX1.Columns("AGO").Width = 700
GridEX1.Columns("AGO").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("AGO").Format = "0.00"
GridEX1.Columns("SEP").Width = 700
GridEX1.Columns("SEP").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("SEP").Format = "0.00"
GridEX1.Columns("OCT").Width = 700
GridEX1.Columns("OCT").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("OCT").Format = "0.00"
GridEX1.Columns("NOV").Width = 700
GridEX1.Columns("NOV").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("NOV").Format = "0.00"
GridEX1.Columns("DIC").Width = 700
GridEX1.Columns("DIC").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("DIC").Format = "0.00"

GridEX1.Columns("TOTAL").Width = 900
GridEX1.Columns("TOTAL").HeaderAlignment = jgexAlignCenter
GridEX1.Columns("TOTAL").Format = "0.00"

GridEX1.Columns("FEC_CESE").Width = 1000
GridEX1.Columns("FEC_CESE").Caption = "FECHA DE CESE"
GridEX1.Columns("FEC_CESE").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("TIP_PLANILLA").Visible = False
GridEX1.Columns("COD_AFP").Visible = False

 
     
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub cmb_Estableci_GotFocus()
'Call CARGA_COMBOS
End Sub

Private Sub cmb_Estableci_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Me.FunctButt2.SetFocus
End If
End Sub

'Public Sub CARGA_COMBOS()
'    Dim strSQL As String
'    strSQL = "SELECT cod_establecimiento + ' - ' + des_establecimiento FROM rh_establecimientos WHERE cod_fabrica = '" & Trim(Me.Txtcod_Fabrica.Text) & "'"
'    Call LlenaCombo(Me.cmb_Estableci, strSQL, cCONNECT)
'End Sub

Private Sub Form_Load()
Fra_Ano.Visible = False
Fra_Fechas.Visible = True
Me.DTPicker1.Value = Date
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If opttodos(0).Value = True Then
        Sopcion = 2
    Else
        Sopcion = 1
    End If
    
    If Option1.Value = True Then
        Sopcion = 3
    End If

    If optpagadas.Value = True Or Option1.Value = True Then
        Reporte1
    End If
    If optfisico.Value = True Then
        Reporte2
    End If
Case "SALIR"
    Unload Me
End Select
End Sub

 
Sub Reporte1()
Dim strSQL As String
'On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String
Ruta = ""

 
Ruta = vRuta & "\RptVacacionesPagadas.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False



oo.Run "reporte", Txtcod_Fabrica.Text, Txt_Tipo.Text, Format(DTPicker1, "yyyy"), cCONNECT, TxtNom_Fabrica.Text, Txt_Planilla.Text, Sopcion, "", Format(DTPicker2, "dd/mm/yyyy")
Set oo = Nothing
Exit Sub

End Sub


  
Sub Reporte2()
Dim strSQL As String
'On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String
Ruta = ""

 
Ruta = vRuta & "\RptVacacionesDescFisico.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", Txtcod_Fabrica.Text, Txt_Tipo.Text, Format(DTPicker1, "yyyy"), cCONNECT, TxtNom_Fabrica.Text, Txt_Planilla.Text, Sopcion
Set oo = Nothing
Exit Sub

End Sub


Private Sub optfisico_Click()
Fra_Ano.Visible = True
Fra_Fechas.Visible = False
End Sub

Private Sub Option1_Click()
Fra_Ano.Visible = False
Fra_Fechas.Visible = True
SendKeys "{TAB}"

End Sub

Private Sub optpagadas_Click()
Fra_Ano.Visible = True
Fra_Fechas.Visible = False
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


Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' GROUP BY  Descripción "
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' GROUP BY  Tip_Planilla,Descripción ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla GROUP BY  Tip_Planilla,Descripción ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
                    SendKeys "{TAB}"
                    
                    'DTPicker1.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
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



Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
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
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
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


