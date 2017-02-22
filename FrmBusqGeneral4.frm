VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmBusqGeneral4 
   Caption         =   "Busqueda de Datos"
   ClientHeight    =   4545
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8250
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4545
   ScaleWidth      =   8250
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8145
      Begin GridEX20.GridEX gexLista 
         Height          =   3585
         Left            =   75
         TabIndex        =   3
         Top             =   210
         Width           =   7965
         _ExtentX        =   14049
         _ExtentY        =   6324
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         TabKeyBehavior  =   1
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   1
         BackColorBkg    =   -2147483624
         ColumnHeaderHeight=   285
         FormatStylesCount=   7
         FormatStyle(1)  =   "FrmBusqGeneral4.frx":0000
         FormatStyle(2)  =   "FrmBusqGeneral4.frx":0138
         FormatStyle(3)  =   "FrmBusqGeneral4.frx":01E8
         FormatStyle(4)  =   "FrmBusqGeneral4.frx":029C
         FormatStyle(5)  =   "FrmBusqGeneral4.frx":0374
         FormatStyle(6)  =   "FrmBusqGeneral4.frx":042C
         FormatStyle(7)  =   "FrmBusqGeneral4.frx":050C
         ImageCount      =   0
         PrinterProperties=   "FrmBusqGeneral4.frx":052C
      End
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "Aceptar"
      Height          =   495
      Left            =   2760
      TabIndex        =   1
      Top             =   3960
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      CausesValidation=   0   'False
      Height          =   495
      Left            =   4080
      TabIndex        =   0
      Top             =   3960
      Width           =   1215
   End
End
Attribute VB_Name = "FrmBusqGeneral4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sQuery As String, bCancel As Boolean
Public oPARENT As Object
Public Ancho As String
Dim Campo As Integer


Public Sub cmdAceptar_Click()
gexLista_DblClick
'Me.Hide
End Sub

Public Sub Cargar_Datos()
    bCancel = False
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(sQuery, cCONNECT)
    If Ancho <> "" Then
        gexLista.Columns("Descripción").Width = Ancho
    End If
End Sub

Private Sub cmdCancelar_Click()
bCancel = True
Unload Me
End Sub
Private Sub Form_Load()
   Campo = 0
End Sub

'Public Sub Form_Unload(Cancel As Integer)
'bCancel = True
'UnloadForm Me
'End Sub
Private Sub gexLista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        gexLista_DblClick
    Else
        If gexLista.RowCount > 0 Then
            Dim rs As New ADODB.Recordset
            Set rs = gexLista.ADORecordset
            rs.MoveFirst
            Call BuscaCampo(rs, rs(Campo).Name, UCase(Chr(KeyAscii)))
            gexLista.MoveToBookmark rs.Bookmark
    '        Call DGridLista.Find(1, jgexContains, UCase(Chr(KeyAscii)))
            Set rs = Nothing
        End If
    End If
End Sub
Private Sub gexLista_DblClick()
With oPARENT
        'If gexLista.RowCount > 0 Then gexLista.ADORecordset.AbsolutePosition = gexLista.RowIndex(gexLista.Row)
                
        .sCodigo = gexLista.Value(gexLista.Columns(1).Index)
        
        If gexLista.Columns.Count > 1 Then
            If IsNull(gexLista.Value(gexLista.Columns(2).Index)) Then
                .sDescripcion = ""
            Else
                .sDescripcion = gexLista.Value(gexLista.Columns(2).Index)
            End If
        End If
    
        If gexLista.Columns.Count >= 3 Then
            .sTipoAdd = gexLista.Value(gexLista.Columns(3).Index)
        End If
        If gexLista.Columns.Count >= 4 Then
            .TipoAdd2 = gexLista.Value(gexLista.Columns(4).Index)
        End If
        If gexLista.Columns.Count >= 5 Then
            .TipoAdd3 = gexLista.Value(gexLista.Columns(5).Index)
        End If

    End With
If Me.Visible Then
    Me.Hide
End If
Unload Me
End Sub

Private Sub gexLista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        KeyCode = 0
        gexLista_DblClick
    End If
    If KeyCode = vbKeyEscape Then cmdCancelar_Click
End Sub

