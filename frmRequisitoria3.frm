VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmRequisitoria3 
   Caption         =   "Agregar Requisitoria"
   ClientHeight    =   3150
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9855
   LinkTopic       =   "Form1"
   ScaleHeight     =   3150
   ScaleWidth      =   9855
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3135
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9855
      Begin VB.TextBox txtobservacion 
         Height          =   885
         Left            =   1800
         MaxLength       =   200
         TabIndex        =   5
         Top             =   1440
         Width           =   7815
      End
      Begin VB.TextBox txtnombre 
         Height          =   285
         Left            =   1800
         MaxLength       =   100
         TabIndex        =   4
         Top             =   1080
         Width           =   6135
      End
      Begin VB.TextBox txtTipo_documento 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3000
         TabIndex        =   3
         Top             =   360
         Width           =   4935
      End
      Begin VB.TextBox txtnrodocumento 
         Height          =   285
         Left            =   1800
         MaxLength       =   20
         TabIndex        =   2
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox txtCod_Tipodoc 
         Height          =   285
         Left            =   1800
         TabIndex        =   1
         Top             =   360
         Width           =   1095
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   540
         Left            =   1800
         TabIndex        =   6
         Top             =   2400
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   953
         Custom          =   $"frmRequisitoria3.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1300
         ControlHeigth   =   510
         ControlSeparator=   10
      End
      Begin VB.Label Label5 
         Caption         =   "Observaciones :"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   10
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Label4 
         Caption         =   "Nombre :"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   9
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Nro Documento :"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1080
         TabIndex        =   7
         Top             =   360
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmRequisitoria3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sOpcion As String
Dim strSQL As String
Public Codigo As String
Public Descripcion As String
Public xAccion As String
Public sFlg_Estado As String
Option Explicit


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName

    Case "GRABAR"
            Call Grabar
       
    Case "SALIR"
        
            Unload Me
        
   Case "SALIR"
        Unload Me
End Select

End Sub
Sub Grabar()
 Dim sOpcion As String
    
 On Error GoTo Fall
   If xAccion = "U" And sFlg_Estado = "E" Then MsgBox "Item se encuentra eliminado, acción denegada", vbCritical, "Atención": Exit Sub
   If xAccion = "D" And sFlg_Estado = "E" Then MsgBox "Item se encuentra eliminado, acción denegada", vbCritical, "Atención": Exit Sub

   If Trim(txtnrodocumento.Text) = "" Then
    MsgBox "Ingrese el Numero de documento"
    Exit Sub
   ElseIf Trim(txtCod_Tipodoc.Text) = "" Then
    MsgBox "Ingrese un Tipo de Documento"
    Exit Sub
   Else
       
    strSQL = "PRECOTEX_TEXTIL..SG_GRABAREQUISITORIA '" & xAccion & "','" & txtCod_Tipodoc & "','" & txtnrodocumento & "','" & txtnombre & "','" & txtobservacion & "','" & vusu & "'"
   
    ExecuteSQL cCONNECT, strSQL
    MsgBox "Se Grabó Correctamente", vbOKOnly
    
   End If
     
Exit Sub
Fall:
MsgBox err.Description
Unload Me
End Sub

Public Sub BuscaTipoDocumento()
    Dim rstAux As ADODB.Recordset
    On Error GoTo Fin
    Dim iCol As Long
        
    strSQL = "EXEC PRECOTEX_TEXTIL..SG_TIPODOCUMENTO"

    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Tipo Documento"
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Codigo").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 5000
        
        If rstAux.RecordCount = 1 Then
            Codigo = rstAux!Codigo
            Descripcion = rstAux!Descripcion
        Else
            If rstAux.RecordCount > 1 Then
                .DGridLista.Columns(1).Width = 1300
                .Show vbModal
            End If
        End If
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            
            txtCod_Tipodoc.Text = Codigo
            txtTipo_documento = Descripcion
            txtnrodocumento.SetFocus
            'SendKeys "{TAB}"
        End If
    End With
    Codigo = "":
    Descripcion = ""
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
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Tipo Documento"
End Sub


Private Sub txtCod_Tipodoc_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Call BuscaTipoDocumento: txtnrodocumento.SetFocus
End Sub


Private Sub txtnombre_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtobservacion.SetFocus
End If
End Sub

Private Sub txtnrodocumento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtnombre.SetFocus
End If
End Sub


