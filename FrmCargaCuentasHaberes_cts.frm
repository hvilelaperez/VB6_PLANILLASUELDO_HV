VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmCargaCuentasHaberes_cts 
   Caption         =   "Carga de Información"
   ClientHeight    =   2700
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6060
   LinkTopic       =   "Form1"
   ScaleHeight     =   2700
   ScaleWidth      =   6060
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   5655
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2280
         TabIndex        =   8
         Top             =   1095
         Width           =   2040
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1440
         MaxLength       =   3
         TabIndex        =   0
         Top             =   1095
         Width           =   825
      End
      Begin VB.TextBox Txt_CodBanco 
         Height          =   285
         Left            =   1440
         TabIndex        =   6
         Top             =   1440
         Width           =   855
      End
      Begin VB.TextBox Txt_Banco 
         Height          =   285
         Left            =   2280
         TabIndex        =   5
         Top             =   1440
         Width           =   3255
      End
      Begin VB.Frame Frame2 
         Height          =   615
         Left            =   458
         TabIndex        =   2
         Top             =   240
         Width           =   3975
         Begin VB.OptionButton OPTCTS 
            Caption         =   "Carga de CTS"
            Height          =   195
            Left            =   2160
            TabIndex        =   4
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton OPTHABERES 
            Caption         =   "Carga de Haberes"
            Height          =   195
            Left            =   240
            TabIndex        =   3
            Top             =   240
            Value           =   -1  'True
            Width           =   1935
         End
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   570
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         Caption         =   "Banco Deposito"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1485
         Width           =   1140
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt4 
      Height          =   510
      Left            =   1800
      TabIndex        =   10
      Top             =   2040
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmCargaCuentasHaberes_cts.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmCargaCuentasHaberes_cts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public codigo As String
Public Descripcion As String
Public scod_fabrica As String
'Dim rstAux As ADODB.Recordset
Dim strSQL As String
Public SAfp As String
Public SSnp As String
Public fabrica As String
Public fabrica_desc As String
Dim vCod_costo As String
Public funcionario As String
'----------------------------------------
Dim SctrSalud As String
Dim SctrPension As String
Dim TrabaPensio As String
Dim AfiEps As String
Dim EsSaVi As String
Dim Sindica As String
Dim Discapa As String

Public stip_trabajador As String
Public FlagRTPS As String


Private Sub Txt_CodBancoKeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_banco (1)
    If Txt_CodBanco = "" Then Busca_banco (2)
    Txt_Cuenta.SetFocus
End If


End Sub

Public Sub Busca_banco(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    strSQL = "Rh_Muestra_Banco '" & Opcion & "','" & Txt_CodBanco & "','" & Txt_Banco & "'"
    
    Txt_CodBanco = ""
    Txt_CodBanco.Tag = ""
    Txt_Banco = ""
    
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("Cod_Banco").Caption = "Codigo"
        .DGridLista.Columns("Cod_Banco").Width = 700
        .DGridLista.Columns("Nom_Banco").Caption = "Banco"
        .DGridLista.Columns("Nom_Banco").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_CodBanco = Trim(rstAux!Cod_Banco)
            Txt_CodBanco.Tag = Trim(rstAux!Cod_Banco)
            Txt_Banco = Trim(rstAux!nom_banco)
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
    "Búsqueda de Banco (" & Opcion & ")"
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub


Sub Grabar()
Dim sRows As Integer
Dim sMes As String, sano As String, STIPO As String
On Error GoTo hand

If OPTHABERES.Value = True Then
    STIPO = 1

Else
    STIPO = 2

End If

strSQL = "EXEC RH_CARGA_CUENTAS_HABERES_CTS '" & STIPO & "','" & Txtcod_Fabrica.Text & "','" & Txt_CodBanco.Text & "'"
    
Call ExecuteSQL(cCONNECT, strSQL)

Unload Me
          
Exit Sub
hand:
    ErrorHandler Err, "DesaBilita Empleado"
End Sub




Private Sub Txt_CodBanco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_banco 2
    FunctButt4.SetFocus
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    Txt_CodBanco.SetFocus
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
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!COD_FABRICA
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


