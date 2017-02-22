VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_RptRatioVacaciones 
   Caption         =   "Ratio de Vacaciones"
   ClientHeight    =   2565
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2565
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   1815
      Left            =   30
      TabIndex        =   3
      Top             =   30
      Width           =   4455
      Begin VB.TextBox TxtDes_Planta 
         Height          =   285
         Left            =   1680
         TabIndex        =   6
         Top             =   990
         Width           =   2610
      End
      Begin VB.TextBox TxtCod_Planta 
         Height          =   285
         Left            =   1260
         TabIndex        =   2
         Top             =   990
         Width           =   375
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2010
         TabIndex        =   5
         Top             =   300
         Width           =   2295
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1260
         MaxLength       =   3
         TabIndex        =   0
         Top             =   300
         Width           =   735
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   1260
         ScrollBars      =   1  'Horizontal
         TabIndex        =   1
         Top             =   660
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2010
         TabIndex        =   4
         Top             =   660
         Width           =   2295
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   315
         Left            =   1260
         TabIndex        =   7
         Top             =   1380
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   108331011
         CurrentDate     =   42772
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Planta:"
         Height          =   195
         Left            =   210
         TabIndex        =   11
         Top             =   1050
         Width           =   495
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   345
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla:"
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   705
         Width           =   900
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   210
         TabIndex        =   8
         Top             =   1410
         Width           =   495
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   870
      TabIndex        =   12
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_RptRatioVacaciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3480
      Top             =   1890
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RptRatioVacaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public sql As String
Public codigo As String
Public Descripcion As String

Private Sub Form_Load()
    dtpFecha.Value = Date
    BuscaFabrica (1)
    BUSCA_TIPTRABAJADOR (1)
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If Txtcod_Fabrica <> "" Then
            Txt_Tipo.SetFocus
            If Txtcod_Fabrica = "001" Then
                Fra_Anomes.Visible = False
                fraSemana.Visible = True
            Else
                Fra_Anomes.Visible = True
                fraSemana.Visible = False
            End If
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
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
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

        TxtCod_Planta.SetFocus
    End If
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% And cod_Fabrica ='" & Txtcod_Fabrica & "'" ' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing

    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub TxtCod_Planta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaPlanta (1)
          FunctButt1.SetFocus
    End If
End Sub

Private Sub TxtDes_Planta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
          BuscaPlanta (2)
    End If
End Sub

Public Sub BuscaPlanta(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

    Set oTipo.oParent = Me
    oTipo.Caption = "Buscar Planta"
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Planta as Codigo, Des_Planta as Descripcion from rh_Planta where Cod_Planta like '%" & TxtCod_Planta & "%' order by codigo"
    Else
        oTipo.sQuery = "select Cod_Planta as Codigo, Des_Planta as Descripcion from rh_Planta where Des_Planta like '%" & TxtDes_Planta & "%' order by descripcion"
    End If
    
    oTipo.Cargar_Datos
    
    oTipo.gexLista.Columns("Codigo").Width = 1400
    oTipo.gexLista.Columns("Descripcion").Width = 5000
    
    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If
    
    If Trim(codigo) <> "" Then
        TxtCod_Planta.Text = codigo
        TxtDes_Planta.Text = Descripcion
        
        codigo = "": Descripcion = ""
    Else
        TxtCod_Planta.Text = ""
        TxtDes_Planta.Text = ""
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim sFabrica As String
    Dim sTipoPlanilla As String
    Dim sPeriodo As String
    Dim sPlanta As String
    Dim strSQLResumen As String
    Dim oRsR As New Recordset
    
    If Year(dtpFecha) < Year(Date) Or Year(dtpFecha) > Year(Date) + 1 Then
        MsgBox "Año seleccionado no es válido", vbCritical, "Mensaje al Usuario"
        Exit Sub
    End If
    
    If Txt_Planilla.Text = "" Then
        sTipoPlanilla = "[" & "TODOS" & "]"
    Else
        sTipoPlanilla = UCase(Trim(Txt_Planilla.Text)) & " [" & UCase(Trim(Txt_Tipo.Text)) & "]"
    End If
    
    If TxtCod_Planta.Text = "" Then
        sPlanta = "[" & "TODOS" & "]"
    Else
        sPlanta = UCase(Trim(TxtDes_Planta))
    End If
 
    strSQLResumen = "EXEC RH_MUESTRA_STATUS_VACACIONES '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & TxtCod_Planta.Text & "','" & vusu & "','" & dtpFecha.Value & "'"

    Set oRsR = CargarRecordSetDesconectado(strSQLResumen, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open App.Path & "\RptRatio_Vacaciones.xlt"
      
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", oRsR, sTipoPlanilla, sPlanta, dtpFecha.Value
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub



