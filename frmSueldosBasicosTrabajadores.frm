VERSION 5.00
Begin VB.Form frmSueldosBasicosTrabajadores 
   Caption         =   "Rpt de sueldos basicos de trabajadores"
   ClientHeight    =   480
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6675
   LinkTopic       =   "Form1"
   ScaleHeight     =   480
   ScaleWidth      =   6675
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdGenerar 
      Caption         =   "&Generar"
      Height          =   255
      Left            =   5250
      TabIndex        =   3
      Top             =   120
      Width           =   1365
   End
   Begin VB.TextBox Txt_Planilla 
      Height          =   285
      Left            =   2100
      TabIndex        =   1
      Top             =   90
      Width           =   3075
   End
   Begin VB.TextBox Txt_Tipo 
      Height          =   285
      Left            =   1500
      TabIndex        =   0
      Top             =   90
      Width           =   555
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Trabajador"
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
      Left            =   60
      TabIndex        =   2
      Top             =   135
      Width           =   1365
   End
End
Attribute VB_Name = "frmSueldosBasicosTrabajadores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String

Dim strSQL As String

Private Sub cmdGenerar_Click()

    On Error GoTo hand

    Dim oo As Object, sRuta As String
    Dim rs As New Recordset
    
    If Trim(Txt_Tipo.Text) = "" Then MsgBox "Seleccione tipo de planilla", vbInformation, Me.Caption: Txt_Tipo.SetFocus: Exit Sub
    
    
    strSQL = "EXEC RH_IMPRESION_SUELDOS_BASICOS_TRABAJADORES '" & Txt_Tipo & "'"
    
    
    Set rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\SueldosBasicosTrabajadores.xlt"
    oo.Visible = True
    
    oo.Run "Reporte", rs, Txt_Tipo.Text & " - " & Txt_Planilla.Text
Exit Sub
hand:
ErrorHandler Err, Me.Caption
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then BUSCA_TIPTRABAJADOR (1)
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    Select Case Tipo
        Case 1:
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla LIKE '%" & Trim(Me.Txt_Tipo.Text) & "%' ORDER BY Tip_Planilla"
                    
                
                    
        Case 2:
                    
                    oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Descripcion LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' ORDER BY Tip_Planilla"
                    
    End Select
    oTipo.Caption = "Tipo Planilla"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        Me.Txt_Tipo = Trim(Codigo)
        Me.Txt_Planilla = Trim(Descripcion)
    Else
        Codigo = ""
        Descripcion = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub
