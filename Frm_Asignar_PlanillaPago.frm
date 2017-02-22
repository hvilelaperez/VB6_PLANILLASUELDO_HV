VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form Frm_Asignar_PlanillaPago 
   Caption         =   "Descuentos De Prestamos Personal"
   ClientHeight    =   6885
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11070
   LinkTopic       =   "Form1"
   ScaleHeight     =   6885
   ScaleWidth      =   11070
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4560
      TabIndex        =   8
      Top             =   6360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Asignar_PlanillaPago.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11055
      Begin VB.Frame Frame2 
         Height          =   1335
         Left            =   120
         TabIndex        =   9
         Top             =   120
         Width           =   10815
         Begin VB.TextBox Txt_Planilla 
            Height          =   285
            Left            =   6960
            TabIndex        =   4
            Top             =   240
            Width           =   1575
         End
         Begin VB.TextBox Txt_Tipo 
            Height          =   285
            Left            =   6480
            TabIndex        =   3
            Top             =   240
            Width           =   495
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   1755
            TabIndex        =   2
            Top             =   240
            Width           =   3705
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   1035
            MaxLength       =   3
            TabIndex        =   1
            Top             =   240
            Width           =   705
         End
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   495
            Left            =   9480
            TabIndex        =   6
            Top             =   120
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
         Begin VB.Frame fraSemana 
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   585
            Left            =   240
            TabIndex        =   12
            Top             =   600
            Visible         =   0   'False
            Width           =   3285
            Begin VB.TextBox txtAnhioSem 
               Height          =   285
               Left            =   840
               TabIndex        =   14
               Top             =   240
               Width           =   690
            End
            Begin VB.TextBox txtSemana 
               Height          =   300
               Left            =   2520
               TabIndex        =   13
               Top             =   240
               Width           =   630
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Año:"
               Height          =   195
               Left            =   45
               TabIndex        =   16
               Top             =   285
               Width           =   330
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Semana :"
               Height          =   195
               Left            =   1800
               TabIndex        =   15
               Top             =   285
               Width           =   675
            End
         End
         Begin VB.Frame Fra_Hialpesa 
            BorderStyle     =   0  'None
            Height          =   615
            Left            =   240
            TabIndex        =   17
            Top             =   600
            Visible         =   0   'False
            Width           =   3255
            Begin MSComCtl2.DTPicker DTPicker1 
               Height          =   300
               Left            =   840
               TabIndex        =   5
               Top             =   240
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               CustomFormat    =   "MMM yyyy"
               Format          =   23986179
               CurrentDate     =   38775
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "Año-Mes"
               Height          =   195
               Left            =   0
               TabIndex        =   18
               Top             =   240
               Width           =   630
            End
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Tipo Planilla"
            Height          =   195
            Left            =   5520
            TabIndex        =   11
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            Height          =   195
            Left            =   240
            TabIndex        =   10
            Top             =   240
            Width           =   570
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4575
         Left            =   120
         TabIndex        =   7
         Top             =   1560
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   8070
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
         Column(1)       =   "Frm_Asignar_PlanillaPago.frx":0093
         Column(2)       =   "Frm_Asignar_PlanillaPago.frx":015B
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Asignar_PlanillaPago.frx":01FF
         FormatStyle(2)  =   "Frm_Asignar_PlanillaPago.frx":0337
         FormatStyle(3)  =   "Frm_Asignar_PlanillaPago.frx":03E7
         FormatStyle(4)  =   "Frm_Asignar_PlanillaPago.frx":049B
         FormatStyle(5)  =   "Frm_Asignar_PlanillaPago.frx":0573
         FormatStyle(6)  =   "Frm_Asignar_PlanillaPago.frx":062B
         ImageCount      =   0
         PrinterProperties=   "Frm_Asignar_PlanillaPago.frx":070B
      End
   End
End
Attribute VB_Name = "Frm_Asignar_PlanillaPago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public Codigo As String
Public Descripcion As String
Public sgrati As String
Dim SAno As String
Dim Smes As String

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    KeyAscii = 0
    FunctButt2.SetFocus
End If
End Sub

Private Sub Form_Load()
'dtpAnoMes.Value = Date
DTPicker1.Value = Date
sgrati = "N"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Reporte
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "BUSCAR"
    mostrar
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Grabar
    Frame3.Visible = False
Case "SALIR"
    Frame3.Visible = False
End Select
End Sub

Private Sub Option1_Click()
sgrati = "N"
End Sub

Private Sub Option2_Click()
sgrati = "S"
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        dtpAnoMes.SetFocus
    End If

End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
            fraSemana.Visible = True
            Fra_Hialpesa.Visible = False
            txtAnhioSem.SetFocus
        Else
            fraSemana.Visible = False
            Fra_Hialpesa.Visible = True
            DTPicker1.SetFocus
     End If
        

    End If

End Sub

Public Sub BUSCA_TIPTRABAJADOR(tipo As Integer)
On Error GoTo hand
    Select Case tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub


Sub mostrar()

On Error GoTo Fin


If Txtcod_Fabrica = "001" And Txt_Tipo = "O" Then
    SAno = txtAnhioSem
    Smes = txtSemana
Else
    SAno = Format(DTPicker1, "yyyy")
    Smes = Format(DTPicker1, "mm")
End If

strSQL = "Rh_Sm_Muestra_Personal_Asignar_Planilla '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & SAno & "','" & Smes & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_Fabrica").Width = 0
GridEX1.Columns("Ano").Width = 0
GridEX1.Columns("Mes").Width = 0
GridEX1.Columns("Cod_Clase_planilla").Width = 0
'GridEX1.Columns("Planilla").Width = 0
      
GridEX1.Columns("Codigo").Width = 800
GridEX1.Columns("Codigo").Caption = "Codigo"
GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Trabajador").Width = 2500
GridEX1.Columns("Trabajador").Caption = "Apellidos y Nombres"
GridEX1.Columns("Trabajador").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Cuota").Width = 800
GridEX1.Columns("Cuota").Caption = "Cuota"
GridEX1.Columns("Cuota").HeaderAlignment = jgexAlignCenter
    
GridEX1.Columns("Monto").Width = 1000
GridEX1.Columns("Monto").Caption = "Descuento"
GridEX1.Columns("Monto").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("Descripcion_clase_planilla").Width = 1500
GridEX1.Columns("Descripcion_clase_planilla").Caption = "Planilla"
GridEX1.Columns("Descripcion_clase_planilla").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("planilla").Width = 1000
GridEX1.Columns("planilla").Caption = "Planilla"
GridEX1.Columns("planilla").HeaderAlignment = jgexAlignCenter

    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Grabar()
On Error GoTo Fin
Dim sTit As String
GridEX1.MoveFirst

    For i = 1 To GridEX1.RowCount
    
    strSQL = "EXEC Rh_Up_Asignar_Planilla '" & Txt_Tipo & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "','" & sgrati & _
    "','002','" & Left(GridEX1.Value(GridEX1.Columns("Codigo").Index), 1) & "','" & Right(GridEX1.Value(GridEX1.Columns("Codigo").Index), 4) & "','" & GridEX1.Value(GridEX1.Columns("SEC").Index) & "'"
    ExecuteSQL cCONNECT, strSQL
    GridEX1.MoveNext
  
    Next
 
    mostrar
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub



Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    txtSemana.SetFocus
End If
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
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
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




Private Sub txtSemana_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    FunctButt2.SetFocus
End If
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptDesc_CuentaCorriente.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), Trim(Txt_Tipo) & "-" & Trim(Txt_Planilla), SAno & Smes
    'oo.Run "REPORTE", strSQL, cCONNECT, Txtcod_Fabrica & "-" & Trim(TxtNom_Fabrica.Text), SAno & Smes
    
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

