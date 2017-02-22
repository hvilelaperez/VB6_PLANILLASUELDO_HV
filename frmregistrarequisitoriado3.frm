VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmregistrarequisitoriado3 
   Caption         =   "Registro de Requisitoriados"
   ClientHeight    =   7320
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13080
   LinkTopic       =   "Form1"
   ScaleHeight     =   7320
   ScaleWidth      =   13080
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Criterios de Busqueda"
      Height          =   1215
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   6255
      Begin VB.TextBox txtnro_documento 
         Height          =   285
         Left            =   1680
         TabIndex        =   4
         Top             =   360
         Width           =   2055
      End
      Begin VB.TextBox txtNombre 
         Height          =   285
         Left            =   1680
         TabIndex        =   3
         Top             =   720
         Width           =   3615
      End
      Begin VB.CommandButton cmdbuscar 
         Caption         =   "Buscar"
         Height          =   375
         Left            =   4800
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Nro Documento"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Nombre"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   720
         Width           =   1335
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   0
      TabIndex        =   0
      Top             =   1320
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmregistrarequisitoriado3.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5340
      Left            =   120
      TabIndex        =   7
      Top             =   1920
      Width           =   12930
      _ExtentX        =   22807
      _ExtentY        =   9419
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmregistrarequisitoriado3.frx":0177
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmregistrarequisitoriado3.frx":04C9
      Column(2)       =   "frmregistrarequisitoriado3.frx":0591
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmregistrarequisitoriado3.frx":0635
      FormatStyle(2)  =   "frmregistrarequisitoriado3.frx":076D
      FormatStyle(3)  =   "frmregistrarequisitoriado3.frx":081D
      FormatStyle(4)  =   "frmregistrarequisitoriado3.frx":08D1
      FormatStyle(5)  =   "frmregistrarequisitoriado3.frx":09A9
      FormatStyle(6)  =   "frmregistrarequisitoriado3.frx":0A61
      FormatStyle(7)  =   "frmregistrarequisitoriado3.frx":0B41
      FormatStyle(8)  =   "frmregistrarequisitoriado3.frx":0FF9
      ImageCount      =   1
      ImagePicture(1) =   "frmregistrarequisitoriado3.frx":1445
      PrinterProperties=   "frmregistrarequisitoriado3.frx":1797
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   840
      Top             =   1320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmregistrarequisitoriado3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Load()
Dim sSeguridad  As String

sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt3.FunctionsUser = sSeguridad
End Sub


Private Sub cmdbuscar_Click()
Call MostrarRequisitoriado
End Sub

Private Sub MostrarRequisitoriado()

On Error GoTo hand
  Dim strSQL As String
      
  strSQL = "EXEC PRECOTEX_TEXTIL..SG_VER_REQUISITORIADOS '" & Trim(txtnro_documento.Text) & "','" & Trim(txtnombre.Text) & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  
  'Call Configura_grid

  
Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"

End Sub
Private Sub Imprimir()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim rsResult As ADODB.Recordset
           
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_Requisitoria.xltm"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", GridEX1.ADORecordset, cCONNECT

    Set oo = Nothing
    Exit Sub
    
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"

End Sub



Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim SFECHA As Date, lvSql As String, I As Integer
On Error GoTo hand

    Select Case ActionName
           Case "REGISTRAR"
                'Load frmRequisitoria
                frmRequisitoria3.xAccion = "I"
                frmRequisitoria3.Show vbModal
                Call MostrarRequisitoriado
            Case "MODIFICAR"
            
                'Load frmRequisitoria
                frmRequisitoria3.xAccion = "U"
                frmRequisitoria3.txtCod_Tipodoc = GridEX1.Value(GridEX1.Columns("Cod_TipoDocIde").Index)
                frmRequisitoria3.txtTipo_documento = GridEX1.Value(GridEX1.Columns("Des_TipoDocum").Index)
                frmRequisitoria3.txtnrodocumento = GridEX1.Value(GridEX1.Columns("Nro_DocIde").Index)
                frmRequisitoria3.txtnombre = GridEX1.Value(GridEX1.Columns("Nombre").Index)
                frmRequisitoria3.txtobservacion = GridEX1.Value(GridEX1.Columns("Observacion").Index)
                frmRequisitoria3.sFlg_Estado = GridEX1.Value(GridEX1.Columns("Flg_estado").Index)
                
                frmRequisitoria3.txtCod_Tipodoc.Enabled = False
                frmRequisitoria3.txtTipo_documento.Enabled = False
                frmRequisitoria3.txtnrodocumento.Enabled = False
                frmRequisitoria3.Show vbModal
                Call MostrarRequisitoriado
            Case "ELIMINAR"
                
                If GridEX1.Value(GridEX1.Columns("Flg_estado").Index) = "E" Then
                    MsgBox "El registro ya fue eliminado, acción denegada", vbCritical, "Atención"
                    Exit Sub
                Else
                    'Load frmRequisitoria
                    frmRequisitoria3.xAccion = "D"
                    frmRequisitoria3.txtCod_Tipodoc = GridEX1.Value(GridEX1.Columns("Cod_TipoDocIde").Index)
                    frmRequisitoria3.txtTipo_documento = GridEX1.Value(GridEX1.Columns("Des_TipoDocum").Index)
                    frmRequisitoria3.txtnrodocumento = GridEX1.Value(GridEX1.Columns("Nro_DocIde").Index)
                    frmRequisitoria3.txtnombre = GridEX1.Value(GridEX1.Columns("Nombre").Index)
                    frmRequisitoria3.txtobservacion = GridEX1.Value(GridEX1.Columns("Observacion").Index)
                    
                    frmRequisitoria3.txtCod_Tipodoc.Enabled = False
                    frmRequisitoria3.txtTipo_documento.Enabled = False
                    frmRequisitoria3.txtnrodocumento.Enabled = False
                    frmRequisitoria3.txtnombre.Enabled = False
                    frmRequisitoria3.txtobservacion.Enabled = False
                    frmRequisitoria3.Show vbModal
                    Call MostrarRequisitoriado
                End If
                
            Case "IMPRIMIR"
                Call Imprimir
               
            
           Case "SALIR"
                Unload Me
    End Select
        


Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName

End Sub

'Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
'    Dim SFECHA As Date, lvSql As String, I As Integer
'On Error GoTo hand
'
'
'
'    Select Case ActionName
'           Case "REGISTRAR"
'                Load frmRequisitoria
'                frmRequisitoria.xAccion = "I"
'                frmRequisitoria.Show vbModal
'                Call MostrarRequisitoriado
'            Case "MODIFICAR"
'
'                Load frmRequisitoria
'                frmRequisitoria.xAccion = "U"
'                frmRequisitoria.txtCod_Tipodoc = GridEX1.Value(GridEX1.Columns("Cod_TipoDocIde").Index)
'                frmRequisitoria.txtTipo_documento = GridEX1.Value(GridEX1.Columns("Des_TipoDocum").Index)
'                frmRequisitoria.txtnrodocumento = GridEX1.Value(GridEX1.Columns("Nro_DocIde").Index)
'                frmRequisitoria.txtNombre = GridEX1.Value(GridEX1.Columns("Nombre").Index)
'                frmRequisitoria.txtobservacion = GridEX1.Value(GridEX1.Columns("Observacion").Index)
'
'                frmRequisitoria.txtCod_Tipodoc.Enabled = False
'                frmRequisitoria.txtTipo_documento.Enabled = False
'                frmRequisitoria.txtnrodocumento.Enabled = False
'                frmRequisitoria.Show vbModal
'                Call MostrarRequisitoriado
'            Case "ELIMINAR"
'
'                If GridEX1.Value(GridEX1.Columns("Flg_estado").Index) = "E" Then
'                    MsgBox "El registro ya fue eliminado, acción denegada", vbCritical, "Atención"
'                    Exit Sub
'                Else
'                    Load frmRequisitoria
'                    frmRequisitoria.xAccion = "D"
'                    frmRequisitoria.txtCod_Tipodoc = GridEX1.Value(GridEX1.Columns("Cod_TipoDocIde").Index)
'                    frmRequisitoria.txtTipo_documento = GridEX1.Value(GridEX1.Columns("Des_TipoDocum").Index)
'                    frmRequisitoria.txtnrodocumento = GridEX1.Value(GridEX1.Columns("Nro_DocIde").Index)
'                    frmRequisitoria.txtNombre = GridEX1.Value(GridEX1.Columns("Nombre").Index)
'                    frmRequisitoria.txtobservacion = GridEX1.Value(GridEX1.Columns("Observacion").Index)
'
'                    frmRequisitoria.txtCod_Tipodoc.Enabled = False
'                    frmRequisitoria.txtTipo_documento.Enabled = False
'                    frmRequisitoria.txtnrodocumento.Enabled = False
'                    frmRequisitoria.txtNombre.Enabled = False
'                    frmRequisitoria.txtobservacion.Enabled = False
'                    frmRequisitoria.Show vbModal
'                    Call MostrarRequisitoriado
'                End If
'
'            Case "IMPRIMIR"
'                Call Imprimir
'
'
'           Case "SALIR"
'                Unload Me
'    End Select
'
'
'
'Exit Sub
'hand:
'    VB.Screen.MousePointer = 0
'    ErrorHandler err, ActionName
'
'End Sub
'
