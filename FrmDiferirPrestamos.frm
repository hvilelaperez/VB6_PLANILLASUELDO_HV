VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmDiferirPrestamos 
   Caption         =   "Diferir Préstamo"
   ClientHeight    =   2130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5565
   LinkTopic       =   "Form1"
   ScaleHeight     =   2130
   ScaleWidth      =   5565
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Fra_Periodo_Mensual 
      Height          =   855
      Left            =   135
      TabIndex        =   7
      Top             =   360
      Visible         =   0   'False
      Width           =   5295
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   2160
         TabIndex        =   8
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "MMMMyyyy"
         Format          =   61341699
         CurrentDate     =   38762
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes Aplicacion :"
         Height          =   195
         Left            =   360
         TabIndex        =   9
         Top             =   360
         Width           =   1500
      End
   End
   Begin VB.Frame fraSemana 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1185
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Visible         =   0   'False
      Width           =   5325
      Begin VB.TextBox txtAnhioSem 
         Height          =   300
         Left            =   960
         TabIndex        =   3
         Top             =   225
         Width           =   750
      End
      Begin VB.TextBox txtSemana 
         Height          =   300
         Left            =   960
         TabIndex        =   2
         Top             =   705
         Width           =   750
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   165
         TabIndex        =   6
         Top             =   285
         Width           =   330
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Semana :"
         Height          =   195
         Left            =   165
         TabIndex        =   5
         Top             =   765
         Width           =   675
      End
      Begin VB.Label lblFecha 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   240
         Left            =   1920
         TabIndex        =   4
         Top             =   720
         Width           =   3225
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1552
      TabIndex        =   0
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmDiferirPrestamos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmDiferirPrestamos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public stipo_trabajador As String
Public scod_trabajador  As String
Public ssec             As String
Public Snombres         As String
Public scod_fabrica  As String
Dim rposi As Boolean
Dim clave As String
Dim Strsql As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Grabar

Case "SALIR"
    Unload Me

End Select
End Sub


Sub Grabar()
Dim sRows As Integer
Dim sMes As String
Dim sano As String
Dim svacaciones As String
On Error GoTo hand

sano = Format(DTPicker1, "yyyy")
sMes = Format(DTPicker1, "mm")
Speriodo = Format(DTPano, "yyyy")


If scod_fabrica = "001" And UCase(stipo_trabajador) = "O" Then
    sMes = txtSemana
    sano = txtAnhioSem
    
End If

Strsql = "EXEC RH_DIFIERE_PAGO_PRESTAMO '" & scod_fabrica & "','" & UCase(stipo_trabajador) & "','" & scod_trabajador & "','" & ssec & "','" & sano & "','" & sMes & "','" & vusu & "'"
    
Call ExecuteSQL(cCONNECT, Strsql)

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "Cuenta Corriente"
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sMes As String, sano As String
Dim SSemana As String, SFECHA As String
Dim strabajador As String, sempresa As String
        
    Strsql = "SELECT RTRIM(Nombre_Trabajador)+' '+ Apellido_Paterno +' '+ Apellido_Materno FROM dbo.TG_Operario WHERE Cod_Fabrica='" & scod_fabrica & "' AND Tip_Trabajador='" & UCase(stipo_trabajador) & "' AND Cod_Trabajador='" & scod_trabajador & "'"
    strabajador = Trim(DevuelveCampo(Strsql, cCONNECT))
        
    Strsql = "SELECT Nom_Fabrica FROM TG_Empresa where cod_fabrica='" & scod_fabrica & "'"
    sempresa = Trim(DevuelveCampo(Strsql, cCONNECT))
                    
    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open App.Path & "\RptDetallePrendas.XLT"

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", scod_fabrica, UCase(stipo_trabajador), scod_trabajador, strabajador, cCONNECT, sempresa
    
    'oo.Run "reporte", cCONNECT, cadena
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Sub mostrar()
On Error GoTo Fin

 
Strsql = "rh_ver_detalle_boletas_descuentos_prendas_saldos '" & scod_fabrica & "','" & UCase(stipo_trabajador) & "','" & scod_trabajador & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)

GridEX1.Columns("Boleta").Width = 1500


GridEX1.Columns("Num_Prendas_Venta").Width = 800
GridEX1.Columns("Num_Prendas_Venta").Caption = "Num.Prendas"

GridEX1.Columns("Num_MovStk").Width = 1200
GridEX1.Columns("Num_MovStk").Caption = "Num.MovStk"

GridEX1.Columns("Fecha").Width = 1200

GridEX1.Columns("Venta").Width = 1000

GridEX1.Columns("Descuento").Width = 1000

GridEX1.Columns("Descripcion").Width = 1500

GridEX1.Columns("Saldo").Width = 1000

GridEX1.Columns("Id").Width = 1000
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
            Me.FunctButt1.SetFocus
        End If
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub


Public Sub BUSCA_SEMANA(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    fecInicio = Trim(DevuelveCampo(Strsql, cCONNECT))
                    Strsql = "SELECT CONVERT(VARCHAR,Fec_Fin,103)  FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    fecFin = Trim(DevuelveCampo(Strsql, cCONNECT))
                    Me.lblFecha.Caption = "Del : " & fecInicio & " Al : " & fecFin
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral3
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me
                    
                    'frmBusqGeneral3.gexLista.Columns(1).Width = 2500
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    oTipo.Ancho = 3500
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtSemana.Text = Trim(codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        
                        fecInicio = Mid(Descripcion, 6, 10)
                        fecFin = Mid(Descripcion, 20, 10)
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    FunctButt1.SetFocus
End Sub

