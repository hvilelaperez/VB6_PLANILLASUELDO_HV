VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Sueldos_Basicos 
   Caption         =   "Sueldos Basicos"
   ClientHeight    =   7500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11370
   LinkTopic       =   "Form1"
   ScaleHeight     =   7500
   ScaleWidth      =   11370
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4440
      TabIndex        =   9
      Top             =   6960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Sueldos_Basicos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   5895
      Left            =   0
      TabIndex        =   8
      Top             =   960
      Width           =   11295
      Begin GridEX20.GridEX GridEX1 
         Height          =   5655
         Left            =   75
         TabIndex        =   10
         Top             =   195
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   9975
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
         Column(1)       =   "Frm_Sueldos_Basicos.frx":0090
         Column(2)       =   "Frm_Sueldos_Basicos.frx":0158
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Sueldos_Basicos.frx":01FC
         FormatStyle(2)  =   "Frm_Sueldos_Basicos.frx":0334
         FormatStyle(3)  =   "Frm_Sueldos_Basicos.frx":03E4
         FormatStyle(4)  =   "Frm_Sueldos_Basicos.frx":0498
         FormatStyle(5)  =   "Frm_Sueldos_Basicos.frx":0570
         FormatStyle(6)  =   "Frm_Sueldos_Basicos.frx":0628
         ImageCount      =   0
         PrinterProperties=   "Frm_Sueldos_Basicos.frx":0708
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11295
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   1440
         MaxLength       =   5
         TabIndex        =   5
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   2760
         TabIndex        =   6
         Top             =   600
         Width           =   3135
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   7920
         TabIndex        =   4
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   7200
         TabIndex        =   3
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2160
         TabIndex        =   2
         Top             =   240
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1440
         MaxLength       =   3
         TabIndex        =   1
         Top             =   240
         Width           =   705
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   9960
         TabIndex        =   7
         Top             =   240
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
      Begin VB.Label Label2 
         Caption         =   "Centro De Costo"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   6240
         TabIndex        =   12
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   570
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   6720
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Sueldos_Basicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Codigo As String
Public DESCRIPCION As String
Public strSQL As String

Public Sub BuscaCosto(Opcion As String)
Dim rstAux As ADODB.Recordset
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Txtcod_Fabrica & "'"
    
    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 700
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Centro = Trim(rstAux!cod_Cencost)
            Txt_Centro.Tag = Trim(rstAux!cod_Cencost)
            Txt_Descosto = Trim(rstAux!DESCRIPCION)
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


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
mostrar
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    FunctButt2.SetFocus
    If Txt_Centro = "" Then BuscaCosto 2
End If
End Sub

Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
    FunctButt2.SetFocus
End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        If Txt_Tipo <> "" Then FunctButt2.SetFocus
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
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(DESCRIPCION)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    FunctButt1.SetFocus
    End Select
    Codigo = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

    strSQL = "rh_muestra_basicos_por_trabajador_empresa '" & Txtcod_Fabrica & "','" & Txt_Centro & "','" & Txt_Tipo & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("CODIGO").Width = 1000
    GridEX1.Columns("CODIGO").Caption = "Codigo"
    GridEX1.Columns("CODIGO").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Paterno").Width = 1800
    GridEX1.Columns("Apellido_Paterno").Caption = "ApellPaterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
       
       
    GridEX1.Columns("Apellido_Materno").Width = 1800
    GridEX1.Columns("Apellido_Materno").Caption = "ApellMaterno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
       
    GridEX1.Columns("Nombre_Trabajador").Width = 2000
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre Trabajador"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Descripcion").Width = 2000
    GridEX1.Columns("Descripcion").Caption = "Concepto"
    GridEX1.Columns("Descripcion").HeaderAlignment = jgexAlignCenter
       
    GridEX1.Columns("Importe").Width = 1000
    GridEX1.Columns("Importe").Caption = "Importe"
    GridEX1.Columns("Importe").HeaderAlignment = jgexAlignCenter
    
       
    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open App.Path & "\Rh_Remun_Fijas.XLT"
   
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, Txtcod_Fabrica + "-" + TxtNom_Fabrica, Txt_Tipo + "-" + Txt_Planilla, Txt_Centro + "-" + Txt_Descosto
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub


