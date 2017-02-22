VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmIncentivosFijos 
   Caption         =   "Incentivos Fijos"
   ClientHeight    =   3990
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6165
   LinkTopic       =   "Form1"
   ScaleHeight     =   3990
   ScaleWidth      =   6165
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox lblSemana_Fin 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   3060
      TabIndex        =   20
      Top             =   2535
      Width           =   2535
   End
   Begin VB.TextBox lblSemana_Inicio 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   3060
      TabIndex        =   19
      Top             =   1920
      Width           =   2535
   End
   Begin FunctionsButtons.FunctButt fnbIncentivos 
      Height          =   510
      Left            =   1650
      TabIndex        =   18
      Top             =   2940
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmIncentivosFijos.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox txtTrabajador 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   1770
      TabIndex        =   16
      Top             =   840
      Width           =   3885
   End
   Begin VB.TextBox txtSemana_Fin 
      Height          =   285
      Left            =   1800
      TabIndex        =   4
      Top             =   2535
      Width           =   1005
   End
   Begin VB.TextBox txtAno_Fin 
      Height          =   285
      Left            =   1800
      TabIndex        =   3
      Top             =   2220
      Width           =   1005
   End
   Begin VB.TextBox txtSemana_Inicio 
      Height          =   285
      Left            =   1800
      TabIndex        =   2
      Top             =   1920
      Width           =   1005
   End
   Begin VB.TextBox txtImporte 
      Height          =   285
      Left            =   1800
      TabIndex        =   0
      Top             =   1305
      Width           =   1005
   End
   Begin VB.TextBox txtAno_Inicio 
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Top             =   1605
      Width           =   1005
   End
   Begin VB.TextBox txtCod_Trabajador 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   4650
      TabIndex        =   10
      Top             =   495
      Width           =   1005
   End
   Begin VB.TextBox txtTip_Trabajador 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   1770
      TabIndex        =   9
      Top             =   510
      Width           =   1005
   End
   Begin VB.TextBox txtCod_Fabrica 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   1770
      TabIndex        =   8
      Top             =   195
      Width           =   1005
   End
   Begin VB.Label Label9 
      Caption         =   "Trabajador :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   17
      Top             =   870
      Width           =   1485
   End
   Begin VB.Label Label8 
      Caption         =   "Año Fin :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   210
      TabIndex        =   15
      Top             =   2265
      Width           =   1485
   End
   Begin VB.Label Label7 
      Caption         =   "Semana Fin :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   210
      TabIndex        =   14
      Top             =   2580
      Width           =   1485
   End
   Begin VB.Label Label6 
      Caption         =   "Año Inicio :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   210
      TabIndex        =   13
      Top             =   1650
      Width           =   1485
   End
   Begin VB.Label Label5 
      Caption         =   "Importe :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   210
      TabIndex        =   12
      Top             =   1350
      Width           =   1485
   End
   Begin VB.Label Label4 
      Caption         =   "Semana Inicio :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   210
      TabIndex        =   11
      Top             =   1965
      Width           =   1485
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   90
      X2              =   5640
      Y1              =   1200
      Y2              =   1200
   End
   Begin VB.Label Label3 
      Caption         =   "Tip_Trabajador :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   7
      Top             =   555
      Width           =   1425
   End
   Begin VB.Label Label2 
      Caption         =   "Cod_Trabajador :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   3060
      TabIndex        =   6
      Top             =   540
      Width           =   1485
   End
   Begin VB.Label Label1 
      Caption         =   "Cod_Fabrica :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   240
      Width           =   1200
   End
End
Attribute VB_Name = "frmIncentivosFijos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strCod_Fabrica As String
Public strTip_Trabajador As String
Public strCod_Trabajador As String
Public strTrabajador As String


Private Sub fnbIncentivos_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC RH_UP_MAN_TG_OPERARIO_INCENTIVOS_FIJO '" & strCod_Fabrica & "','" & strTip_Trabajador & "','" & strCod_Trabajador & _
"','" & txtimporte.Text & "','" & txtAno_Inicio.Text & "','" & txtSemana_Inicio.Text & "','" & txtAno_Fin.Text & "','" & txtSemana_Fin.Text & "','" & vusu & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "Dias Compensados"
End Sub

Private Sub Form_Load()
    Txtcod_Fabrica.Text = strCod_Fabrica
    TxtTip_Trabajador.Text = strTip_Trabajador
    TxtCod_Trabajador.Text = strCod_Trabajador
    txtTrabajador.Text = strTrabajador
    
    
Dim adoRs As ADODB.Recordset
Dim strSQL As String

strSQL = "EXEC RH_SM_TG_OPERARIO_INCENTIVOS_FIJO '" & strCod_Fabrica & "','" & strTip_Trabajador & "','" & strCod_Trabajador & "' "
Set adoRs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If adoRs.State <> adStateOpen Then Exit Sub
If adoRs.RecordCount = 0 Then Exit Sub

txtimporte.Text = adoRs("Importe").Value
txtAno_Inicio.Text = adoRs("Ano_Inicio").Value
txtSemana_Inicio.Text = adoRs("Semana_Inicio").Value
Call Me.BUSCA_SEMANA(1, txtAno_Inicio, txtSemana_Inicio, lblSemana_Inicio)

txtAno_Fin.Text = adoRs("Ano_Fin").Value
txtSemana_Fin.Text = adoRs("Semana_Fin").Value
Call Me.BUSCA_SEMANA(1, txtAno_Fin, txtSemana_Fin, lblSemana_Fin)
    
End Sub

Private Sub txtImporte_GotFocus()
    SelectionText txtimporte
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
         SendKeys "{TAB}"
Else
    SoloNumeros txtimporte, KeyAscii, True, 2
End If
End Sub

Private Sub txtAno_Inicio_GotFocus()
    SelectionText txtAno_Inicio
End Sub

Private Sub txtAno_Inicio_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
         SendKeys "{TAB}"
Else
    SoloNumeros txtAno_Inicio, KeyAscii, False, 0, 4
End If
End Sub

Private Sub txtAno_Fin_GotFocus()
    SelectionText txtAno_Inicio
End Sub

Private Sub txtAno_Fin_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
         SendKeys "{TAB}"
Else
    SoloNumeros txtAno_Fin, KeyAscii, False, 0, 4
End If
End Sub

Private Sub txtSemana_Inicio_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.txtSemana_Inicio.Text) = "" Then
            Call Me.BUSCA_SEMANA(3, txtAno_Inicio, txtSemana_Inicio, lblSemana_Inicio)
        Else
            Call Me.BUSCA_SEMANA(1, txtAno_Inicio, txtSemana_Inicio, lblSemana_Inicio)
        End If
    Else
        Call SoloNumeros(Me.txtSemana_Inicio, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub txtSemana_Fin_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.txtSemana_Fin.Text) = "" Then
            Call Me.BUSCA_SEMANA(3, txtAno_Fin, txtSemana_Fin, lblSemana_Fin)
        Else
            Call Me.BUSCA_SEMANA(1, txtAno_Fin, txtSemana_Fin, lblSemana_Fin)
        End If
    Else
        Call SoloNumeros(Me.txtSemana_Fin, KeyAscii, False, 0, 2)
    End If
End Sub

Public Sub BUSCA_SEMANA(Tipo As Integer, _
ByRef txtAno As TextBox, ByRef txtSemana As TextBox, ByRef lblSemana As TextBox)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM " & _
                        "WHERE Ano = '" & txtAno.Text & "' AND SEMANA = '" & txtSemana.Text & "' order by Fec_Inicio"
                    lblSemana.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    SendKeys "{TAB}"
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oPARENT = Me

                    If Tipo = 3 Then
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM " & _
                            "WHERE Ano = '" & txtAno.Text & "' order by Fec_Inicio"
                    End If
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        txtSemana.Text = Trim(codigo)
                        lblSemana.Text = Trim(Descripcion)
                        codigo = "": Descripcion = ""
                        SendKeys "{TAB}"
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
End Sub
