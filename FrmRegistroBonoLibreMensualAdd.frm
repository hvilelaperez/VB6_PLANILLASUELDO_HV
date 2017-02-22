VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRegistroBonoLibreMensualAdd 
   Caption         =   "Adicionar / Modificar Bono Libe Mensual"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5250
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2400
   ScaleWidth      =   5250
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Txt_Tipo 
      Height          =   285
      Left            =   1320
      MaxLength       =   1
      ScrollBars      =   1  'Horizontal
      TabIndex        =   0
      Top             =   720
      Width           =   735
   End
   Begin VB.TextBox Txt_Planilla 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2070
      TabIndex        =   8
      Top             =   720
      Width           =   2295
   End
   Begin VB.TextBox Txt_Importe 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1320
      MaxLength       =   15
      TabIndex        =   1
      Text            =   "0"
      Top             =   1180
      Width           =   1080
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   1680
      TabIndex        =   2
      Top             =   1680
      Width           =   2550
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmRegistroBonoLibreMensualAdd.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "mm-yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   10250
         SubFormatType   =   0
      EndProperty
      Height          =   300
      Left            =   1320
      TabIndex        =   3
      Top             =   240
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "  yyyy"
      Format          =   121700355
      CurrentDate     =   38838
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "mm-yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   10250
         SubFormatType   =   0
      EndProperty
      Height          =   300
      Left            =   3360
      TabIndex        =   4
      Top             =   255
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "MM"
      Format          =   121700355
      CurrentDate     =   38838
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Planilla"
      Height          =   195
      Left            =   240
      TabIndex        =   9
      Top             =   765
      Width           =   855
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Año"
      Height          =   195
      Left            =   240
      TabIndex        =   7
      Top             =   285
      Width           =   285
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Mes"
      Height          =   195
      Left            =   2880
      TabIndex        =   6
      Top             =   285
      Width           =   300
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Importe Bono"
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   1200
      Width           =   945
   End
End
Attribute VB_Name = "FrmRegistroBonoLibreMensualAdd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Public Saccion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GRABAR"
        Grabar
    Case "CANCELAR"
        Unload Me

End Select
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
           
        End If
        Txt_Importe.SetFocus

    End If
    
End Sub
Public Sub BUSCA_TIPTRABAJADOR(tipo As Integer)
On Error GoTo hand
    Select Case tipo
        Case 1:
            strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' And cod_Fabrica ='001'"
            Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))

        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If tipo = 2 Then
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "% And cod_Fabrica ='001'" ' ORDER BY Descripción"
            Else
                oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla WHERE cod_Fabrica ='001' ORDER BY Descripción"
            End If
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                Me.Txt_Tipo.Text = Trim(Codigo)
                Me.Txt_Planilla.Text = Trim(Descripcion)
                
            End If
            Set oTipo = Nothing
            Set rs = Nothing

    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub Txt_Importe_GotFocus()
SelectionText Txt_Importe
End Sub

Private Sub Txt_Importe_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    FunctButt1.SetFocus
Else
    Call SoloNumeros(Txt_Importe, KeyAscii, True, 2)
End If
End Sub

Sub Grabar()
Dim sRows As Integer
On Error GoTo hand

strSQL = "EXEC RH_GUARDAR_BONO_LIBRE_MENSUAL '" & Saccion & "','" & DTPicker1.Year & "','" & Format(DTPicker2.Month, "00") & _
"','" & Txt_Tipo.Text & "'," & Txt_Importe & ",'" & vusu & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler err, "Dias Compensados"
End Sub



