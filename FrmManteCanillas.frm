VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form FrmManteCanillas 
   Caption         =   "Mantenimiento Canillas"
   ClientHeight    =   6090
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6990
   LinkTopic       =   "Form1"
   ScaleHeight     =   6090
   ScaleWidth      =   6990
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Txt_Canilla 
      Height          =   285
      Left            =   1800
      MaxLength       =   3
      TabIndex        =   4
      Top             =   4440
      Width           =   945
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   120
      TabIndex        =   10
      Top             =   0
      Width           =   6735
      Begin VB.CommandButton Cmd_Buscar 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   5160
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox Txt_Desmaquina 
         Height          =   285
         Left            =   1680
         TabIndex        =   12
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox Txt_cmaquina 
         Height          =   285
         Left            =   960
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Maquina :"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   705
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   1680
      TabIndex        =   7
      Top             =   5520
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmManteCanillas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1320
      Left            =   0
      TabIndex        =   8
      Top             =   4200
      Width           =   6945
      Begin VB.TextBox Txt_Peso 
         Height          =   285
         Left            =   1800
         TabIndex        =   6
         Text            =   "0"
         Top             =   960
         Width           =   975
      End
      Begin VB.TextBox txtDes_canilla 
         Height          =   285
         Left            =   1800
         TabIndex        =   5
         Top             =   600
         Width           =   2895
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Peso"
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   960
         Width           =   360
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   650
         Width           =   840
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Canilla"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   465
      End
   End
   Begin VB.Frame fraLista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3525
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   6960
      Begin GridEX20.GridEX gexLista 
         Height          =   3135
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   6750
         _ExtentX        =   11906
         _ExtentY        =   5530
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "FrmManteCanillas.frx":01A6
         FormatStyle(2)  =   "FrmManteCanillas.frx":02DE
         FormatStyle(3)  =   "FrmManteCanillas.frx":038E
         FormatStyle(4)  =   "FrmManteCanillas.frx":0442
         FormatStyle(5)  =   "FrmManteCanillas.frx":051A
         FormatStyle(6)  =   "FrmManteCanillas.frx":05D2
         FormatStyle(7)  =   "FrmManteCanillas.frx":06B2
         ImageCount      =   0
         PrinterProperties=   "FrmManteCanillas.frx":06D2
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   4800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmManteCanillas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim sTipo As String

Public codigo As String, Descripcion As String

Public Sub HABILITA_DATOS()
    If sTipo <> "U" Then
        Me.Txt_Canilla.Enabled = True
    End If
    Me.txtDes_canilla.Enabled = True
    Txt_Peso.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Txt_Canilla.Enabled = False
    txtDes_canilla.Enabled = False
    'Txt_Peso.Enabled = False
End Sub

Sub CARGA_GRID()



    
    Strsql = "EXEC Hi_UP_MAN_CANILLAS 'V','" & Txt_cmaquina & "','" & Txt_Canilla & "','" & Txt_Desmaquina & "','" & CDbl(Txt_Peso) & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    SetGeneralGridEX gexLista, 0, 1
    
     Call Configurar_Grid
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
    Else
        gexLista.Enabled = False
    End If
End Sub

Public Sub CARGA_DATOS()
    If Me.gexLista.RowCount > 0 Then
        Me.Txt_Canilla.Text = gexLista.Value(gexLista.Columns("Cod_Canilla").Index)
        Me.txtDes_canilla.Text = gexLista.Value(gexLista.Columns("Descripcion").Index)
        Me.Txt_Peso.Text = gexLista.Value(gexLista.Columns("Peso").Index)
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
    Me.Txt_Canilla = ""
    Me.txtDes_canilla.Text = ""
    Me.Txt_Peso = 0
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    If Me.txtDes_canilla = "" Then
    End If
End Function

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans
        
        
        

        Strsql = "EXEC Hi_UP_MAN_CANILLAS '" & _
        sTipo & "','" & _
        Txt_cmaquina & "','" & _
        Txt_Canilla & "','" & txtDes_canilla & "','" & Txt_Peso & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        

        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub

Sub ELIMINAR_DATOS()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
       
        Strsql = "EXEC Hi_UP_MAN_CANILLAS '" & _
        sTipo & "','" & _
        Txt_cmaquina & "','" & _
        Txt_Canilla & "','" & txtDes_canilla & "','" & Txt_Peso & "'"
        Con.Execute Strsql
    
    Con.CommitTrans
    

    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Eliminar_Datos"

End Sub

Private Sub Command1_Click()

End Sub

Private Sub Cmd_Buscar_Click()
CARGA_GRID
Call INHABILITA_DATOS
End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.Txt_Canilla.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtDes_canilla.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If ELIMINAR = vbYes Then
                sTipo = "D"
                If VALIDA_DATOS Then
                    Call ELIMINAR_DATOS
                    Call CARGA_GRID
                    sTipo = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                sTipo = ""
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
         Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub Configurar_Grid()
    Me.gexLista.Columns("Cod_Canilla").Caption = "Codigo"
    Me.gexLista.Columns("Cod_Canilla").Width = 1000
    Me.gexLista.Columns("Cod_Maquina").Width = 1000
    Me.gexLista.Columns("Cod_Maquina").Caption = "Maquina"
    
    Me.gexLista.Columns("Descripcion").Width = 2500
End Sub

Private Sub txtCod_Calidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Txt_canilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub Txt_Cmaquina_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
Dim SQL As String
        KeyAscii = 0
        SQL = "select Des_maquina from HI_maquinas_Continuas where cod_Tipo_uster='01' and  cod_maquina='" & Txt_cmaquina & "'"
        Txt_Desmaquina = Trim(DevuelveCampo(SQL, cCONNECT))
        Cmd_Buscar.SetFocus
                
        If Txt_Desmaquina = "" Then
            MsgBox "Maquina No Existe ........"
            Txt_cmaquina.SetFocus
            Exit Sub
        End If
          
    End If


End Sub

Private Sub txtDes_Calidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Txt_Peso_GotFocus()
SelectionText Txt_Peso
End Sub

Private Sub Txt_Peso_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txtDes_canilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub
